// A team workbook (docs/design/teamware-over-http.md): this workbook is one a
// sheet-server keeps, which a small team edits together. Each change a
// person makes here is applied at once, then sent as an operation (the
// command, and the lines of the workbook's text it changed, teamtext.ts); the
// server keeps it, in its order, or refuses it when someone changed the same
// lines (or the sheet's shape) first. Others' operations come back on a
// long-poll and are applied here as they arrive. Undo takes back this
// person's own last kept change, as a new operation.
//
// What reaches the server is a Transport (the page's `http`, the token sent
// by the page itself; a stand-in in the tests), so nothing here is the page's.
import { applyChanges, changesBetween, inverse, keyedLines, sheetOfKey, textOfLines } from "./teamtext.ts";
import type { Change } from "./teamtext.ts";
import { writeSheetFile } from "./file.ts";
import { field, textOfFile, unfield } from "./textform.ts";
import type { Commands, Outcome, Params } from "./commands.ts";
import type { Workbook } from "./workbook.ts";
import { parseLine } from "./recorder.ts";
import { addrOf, keyOf } from "./address.ts";
import type { Addr } from "./address.ts";
import { undone, whereTo } from "./moves.ts";
import type { Move } from "./moves.ts";

export interface Answer {
  readonly status: number;   // 0: nothing came back
  readonly text: string;
  readonly error?: string;
}
export type Transport = (method: string, path: string, body?: string) => Promise<Answer>;

// A transport over the page's `http`, its token in the Authorization header
// (sent by the page, never by sae on its behalf).
export function pageTransport(token: string): Transport {
  return async (method, path, body) => {
    const res = await http.fetch({ method, url: path, headers: { Authorization: `Bearer ${token}` }, body, contentType: "application/json" });
    return { status: res.status, text: res.text, error: res.error };
  };
}

// The commands whose change moves cells about on their sheet: an edit made
// from before one of these is refused there (its addresses moved under it).
export const RESHAPING = new Set(["rows.insert", "rows.delete", "columns.insert", "columns.delete", "columns.move", "data.sort", "data.sortAscending",
  "data.sortDescending", "table.sort", "data.subtotal", "data.removeDuplicates"]);

// The commands that would put another workbook in this one's place.
const REPLACING = new Set(["file.open", "file.new", "file.importText", "file.import"]);

// A structural edit an op made, on a sheet (its name as a key has it).
export interface SheetMove { readonly sheet: string; readonly move: Move }

// What the history of a cell lists: a kept change to it, or (moved) where it
// was before a structural edit moved it here ("" when the edit made it: an
// inserted row, a place a moved block left).
export interface Changed { readonly rev: number; readonly who: string; readonly at: number; readonly cmd: string; readonly was: string; readonly now: string; readonly moved?: string }

interface Op {
  readonly id: string;
  readonly cmd: string;
  readonly structure: readonly string[];
  readonly changes: readonly Change[];
  readonly moves?: readonly SheetMove[];
  readonly undo?: true;       // a take-back of this person's own edit
  readonly redo?: true;
}

interface Kept { readonly rev: number; readonly op: Op }

// Someone else here, and the cell they are on.
export interface Person { readonly name: string; readonly cell: string }

// A command that may have changed the workbook: its id, the sheet it ran
// on, and (a paste) whether it moved what was cut.
export interface TeamEdit { readonly id: string; readonly sheet: string; readonly cut: boolean }

// What the Commands it is attached to ask of it (commands.ts's `team`).
export interface TeamHook {
  before(id: string, params: Params): Promise<Outcome | null>;
  edited(cmd: string, done: readonly TeamEdit[]): void;
}

let opSeq = 0;

export class TeamBook implements TeamHook {
  readonly #cmds: Commands;
  readonly #wb: Workbook;
  readonly #send: Transport;
  readonly name: string;
  readonly #me: string;
  // The server's workbook as far as this page has heard: its revision and lines.
  rev = 0;
  #lines = new Map<string, string>();
  // This person's edits not yet kept, in order, and the lines the workbook here shows (the server's, with them).
  readonly #pending: Op[] = [];
  #local = new Map<string, string>();
  // This person's kept edits, newest last (what Undo takes back), and the undone ones (Redo).
  readonly #mine: Kept[] = [];
  readonly #undone: Op[] = [];
  // What the team line says (and the last refusal, notice, which stays until
  // this person's next edit), who is here, and where this person is (a key:
  // sheet, tab, cell), sent with each poll.
  status = "";
  #notice = "";
  people: Person[] = [];
  where: () => string = () => "";
  // The structural edits the command running made (Workbook.onMove), for its op.
  readonly #moves: SheetMove[] = [];
  #sending = false;
  #following = false;
  #closed = false;
  // Every change of state goes through this, one at a time.
  #queue: Promise<unknown> = Promise.resolve();
  // Told when the team line changed (onChange), and when the workbook here
  // was read again from the server's (onShown): only then does the page
  // show it again, so what a person is typing in the formula bar stays.
  onChange: () => void = () => {};
  onShown: () => void = () => {};
  // The log of what happened, for the specs (print in the page).
  log: (line: string) => void = () => {};

  constructor(cmds: Commands, wb: Workbook, send: Transport, name: string, me: string) {
    this.#cmds = cmds;
    this.#wb = wb;
    this.#send = send;
    this.name = name;
    this.#me = me;
    wb.onMove = (sheet, move) => { this.#moves.push({ sheet: field(sheet), move }); };
  }

  #serial<T>(fn: () => Promise<T>): Promise<T> {
    const next = this.#queue.then(fn, fn);
    this.#queue = next.catch(() => {});
    return next;
  }

  // The workbook from the server, made if `create` and it is not there yet
  // (from what this page shows now). "" when open, else why not.
  open(create = false): Promise<string> {
    return this.#serial(async () => {
      let a = await this.#send("GET", `/api/books/${this.name}`);
      if (a.status === 404 && create) {
        // Made from what this page shows, under the team workbook's name.
        this.#wb.name = this.name;
        const lines = keyedLines(this.#text());
        const made = await this.#send("POST", `/api/books/${this.name}`, JSON.stringify(this.#wire({ id: this.#id(), cmd: "create", structure: [], changes: changesBetween(new Map(), lines) }, 0)));
        if (made.status !== 200) return `could not make ${this.name}: ${this.#why(made)}`;
        a = await this.#send("GET", `/api/books/${this.name}`);
      }
      if (a.status !== 200) return `could not open ${this.name}: ${this.#why(a)}`;
      const got = JSON.parse(a.text) as { rev: number; text: string };
      this.rev = got.rev;
      this.#lines = keyedLines(got.text);
      await this.#show(new Map(this.#lines));
      this.#say(`${this.name}, revision ${this.rev}`);
      return "";
    });
  }

  // Others' edits, as they come, until close().
  follow(): void {
    if (this.#following) return;
    this.#following = true;
    void (async () => {
      while (!this.#closed) {
        const a = await this.#send("GET", `/api/books/${this.name}/ops?since=${this.rev}&wait=10&cell=${encodeURIComponent(this.where())}`);
        if (this.#closed) break;
        if (a.status === 200) await this.#serial(() => this.#heard(JSON.parse(a.text)));
        else {
          this.#say(`not connected (${this.#why(a)}); trying again`);
          await new Promise((r) => setTimeout(r, 2000));
        }
      }
    })();
  }

  close(): void { this.#closed = true; }

  // Asked before each command: refused in a team workbook, or Undo and Redo
  // done here (they take back this person's own kept edits).
  async before(id: string, _params: Params): Promise<Outcome | null> {
    this.#moves.length = 0;
    if (REPLACING.has(id)) return { ok: false, message: `${this.name} is a team workbook: open another one beside it instead (New Workbook)`, changed: [] };
    if (id === "edit.undo") return this.#serial(() => this.#takeBack());
    if (id === "edit.redo") return this.#serial(() => this.#doAgain());
    return null;
  }

  // Told after each command that may have changed the workbook (the
  // outermost one, a script's or a macro's whole run once): its lines now,
  // against what the workbook showed before it, are the op. At once, before
  // anything else runs: the workbook and #local agree until then (Commands
  // hold() keeps the server's versions from landing while a command runs).
  edited(cmd: string, done: readonly TeamEdit[]): void {
    const now = keyedLines(this.#text());
    const changes = changesBetween(this.#local, now);
    const moves = this.#moves.splice(0);
    if (!changes.length) return;
    this.#local = now;
    this.#undone.length = 0;
    if (this.#notice) { this.#notice = ""; this.onChange(); }
    const structure = [...new Set(done.filter((d) => RESHAPING.has(d.id) || d.cut).map((d) => field(d.sheet)))];
    this.#pending.push({ id: this.#id(), cmd, structure, changes, ...(moves.length ? { moves } : {}) });
    this.#pump();
  }

  // Every kept change to the cell (or other key) `key`, oldest first, as the
  // server's log has them; a cell followed back through the rows and columns
  // inserted, deleted and moved and the sorts that brought it here (each such
  // move an entry of its own, where it was before). Or why not.
  async history(key: string): Promise<Changed[] | string> {
    const sheet = sheetOfKey(key), cell = addrOf(key.slice(sheet.length + 1));
    if (!cell) return this.#changesTo(key);
    const a = await this.#send("GET", `/api/books/${this.name}/moves`);
    if (a.status !== 200) return this.#why(a);
    const ops = (JSON.parse(a.text) as { rev: number; who: string; at: number; cmd: string; moves: SheetMove[] }[]).sort((x, y) => y.rev - x.rev);
    // Newest first: the cell's address since each move, and the moves themselves.
    const spans: { key: string; after: number; upTo: number }[] = [], out: Changed[] = [];
    let here: Addr | null = cell, upTo = Infinity;
    for (const o of ops) {
      const mine = o.moves.filter((m) => m.sheet === sheet);
      if (!mine.length) continue;
      let was: Addr | null = here!;
      for (const m of [...mine].reverse()) if (was) was = whereTo(undone(m.move))(was);
      if (was && keyOf(was) === keyOf(here!)) continue;
      spans.push({ key: `${sheet}\t${keyOf(here!)}`, after: o.rev, upTo });
      out.push({ rev: o.rev, who: o.who, at: o.at, cmd: o.cmd, was: "", now: "", moved: was ? keyOf(was) : "" });
      upTo = o.rev - 1;
      here = was;
      if (!here) break;
    }
    if (here) spans.push({ key: `${sheet}\t${keyOf(here)}`, after: 0, upTo });
    for (const k of new Set(spans.map((x) => x.key))) {
      const got = await this.#changesTo(k);
      if (typeof got === "string") return got;
      out.push(...got.filter((c) => spans.some((x) => x.key === k && c.rev > x.after && c.rev <= x.upTo)));
    }
    return out.sort((x, y) => x.rev - y.rev);
  }

  // Every kept change to `key` as it is spelt, oldest first; or why not.
  async #changesTo(key: string): Promise<Changed[] | string> {
    const a = await this.#send("GET", `/api/books/${this.name}/history?key=${encodeURIComponent(key)}`);
    return a.status === 200 ? JSON.parse(a.text) : this.#why(a);
  }

  // The workbook's text at revision `rev`, or null (with why in the team line).
  async textAt(rev: number): Promise<string | null> {
    const a = await this.#send("GET", `/api/books/${this.name}/text?rev=${rev}`);
    if (a.status === 200) return a.text;
    this.#say(`no revision ${rev}: ${a.text || this.#why(a)}`);
    return null;
  }

  // How many edits are on their way.
  get waiting(): number { return this.#pending.length; }

  // ---- sending

  #pump(): void {
    if (this.#sending || !this.#pending.length) return;
    this.#sending = true;
    void (async () => {
      while (this.#pending.length && !this.#closed) {
        const op = this.#pending[0];
        const a = await this.#send("POST", `/api/books/${this.name}/ops`, JSON.stringify(this.#wire(op, this.rev)));
        if (a.status === 200) {
          // Kept: heard back in order (with whatever others did first) before the next is sent.
          const kept = JSON.parse(a.text) as { rev: number };
          const r = await this.#send("GET", `/api/books/${this.name}/ops?since=${this.rev}`);
          await this.#serial(async () => {
            if (r.status === 200) await this.#heard(JSON.parse(r.text));
            if (op.undo) this.#undone.push({ ...op, undo: undefined } as Op);
            else this.#mine.push({ rev: kept.rev, op });
          });
        } else if (a.status === 409) {
          await this.#serial(() => this.#refused(op, JSON.parse(a.text)));
        } else {
          // Not reached, or the server failed: try the same op again (the server knows it by its id).
          this.#say(`not sent (${this.#why(a)}); trying again`);
          await new Promise((r) => setTimeout(r, 2000));
        }
      }
      this.#sending = false;
    })();
  }

  // The server refused `op`: what it said, the workbook put back to the
  // server's (with this person's other edits still on their way).
  async #refused(op: Op, answer: { conflict: { key: string; why: string; rev: number; who: string; at: number; cmd: string } }): Promise<void> {
    // Only this op: the later ones still waiting are sent as they are, and the
    // server refuses any whose lines this one had changed.
    const at = this.#pending.indexOf(op);
    if (at >= 0) this.#pending.splice(at, 1);
    const c = answer.conflict;
    const where = c.key.endsWith("\t") ? `the sheet ${c.key.slice(0, -1)}` : describeKey(c.key);
    const when = c.at ? new Date(c.at).toTimeString().slice(0, 5) : "";
    const theirs = describeCmd(c.cmd);
    const what = c.why === "reshaped" ? `${c.who} changed the shape of ${sheetOfKey(c.key) || "the workbook"} (${theirs}) at ${when} (revision ${c.rev}) after you began, so its cells moved`
      : c.why === "edited" ? `${c.who} changed ${where} (${theirs}) at ${when} (revision ${c.rev}) after you began, and yours moves its cells`
      : `${c.who} changed ${where} (${theirs}) at ${when} (revision ${c.rev}) after you began`;
    const verb = op.undo ? "Not undone" : "Not kept";
    await this.#show(this.#serverWithPending());
    this.#notice = `${verb}: your ${describeCmd(op.cmd)}. ${what}; the sheet shows theirs now. ${op.undo ? "" : "Make your change again to replace it."}`.replace(/\s+$/, "");
    this.#say("");
    this.log(`team: refused ${op.cmd}: ${c.why} ${c.key.replace("\t", "!")} by ${c.who} r${c.rev}`);
  }

  // ---- hearing

  async #heard(got: { rev: number; ops: { rev: number; id: string; who: string; cmd: string; changes: [string, string, string][] }[]; people?: Person[] }): Promise<void> {
    if (got.people) this.people = got.people.filter((p) => p.name !== this.#me);
    let others = 0;
    // The keys others changed: what the workbook here may need to show anew.
    const touched = new Set<string>();
    for (const o of got.ops) {
      if (o.rev <= this.rev) continue;
      applyChanges(this.#lines, o.changes.map(([key, was, now]) => ({ key, was, now })));
      this.rev = o.rev;
      const mine = this.#pending.findIndex((p) => p.id === o.id);
      if (mine === 0) this.#pending.shift();
      else {
        others++;
        for (const [key] of o.changes) touched.add(key);
        this.log(`team: r${o.rev} ${o.who}: ${o.cmd}`);
      }
    }
    if (others) {
      // Plain cell edits are set in their cells; anything else, the workbook read again from its text.
      await this.#cmds.hold(async () => {
        if (!(await this.#patched(touched))) await this.#reread(this.#serverWithPending());
      });
      this.onShown();
    }
    this.#say(others ? `${this.name}, revision ${this.rev}: ${got.ops.filter((o) => o.rev <= this.rev).slice(-1)[0]?.who ?? ""} changed it` : `${this.name}, revision ${this.rev}`);
  }

  // ---- undo and redo: this person's own kept edits

  async #takeBack(): Promise<Outcome> {
    const last = this.#mine.pop();
    if (!last) return { ok: false, message: "nothing of yours to undo in this team workbook", changed: [] };
    return this.#local_(last.op.changes, `Undo ${last.op.cmd}`, true, false, last.op.moves, last.op.structure);
  }

  async #doAgain(): Promise<Outcome> {
    const op = this.#undone.pop();
    if (!op) return { ok: false, message: "nothing to redo", changed: [] };
    return this.#local_(inverse(op.changes), op.cmd.replace(/^Undo /, ""), false, true, op.moves, op.structure);
  }

  // A take-back (or redo) applied here and sent as an op; the moves it makes
  // are those of the op it takes back (or of the undo it does again), undone,
  // and it changes the shape of the same sheets (P3: so an edit made from
  // before it is refused there, as against the op itself).
  async #local_(changes: readonly Change[], cmd: string, undo: boolean, redo: boolean, moved: readonly SheetMove[] | undefined, structure: readonly string[]): Promise<Outcome> {
    const moves = (moved ?? []).map((m) => ({ sheet: m.sheet, move: undone(m.move) })).reverse();
    const back = undo ? inverse(changes) : [...changes];
    const shown = new Map(this.#local);
    applyChanges(shown, back);
    await this.#show(shown);
    const op: Op = { id: this.#id(), cmd, structure: [...structure], changes: back, ...(moves.length ? { moves } : {}), ...(undo ? { undo: true as const } : {}), ...(redo ? { redo: true as const } : {}) };
    this.#pending.push(op);
    this.#pump();
    return { ok: true, message: `${cmd}: sent`, changed: back.map((c) => describeKey(c.key)) };
  }

  // ---- the workbook here

  #text(): string { return textOfFile(writeSheetFile(this.#wb)); }

  // The server's lines, and this person's edits still on their way over them.
  #serverWithPending(): Map<string, string> {
    const out = new Map(this.#lines);
    for (const p of this.#pending) applyChanges(out, p.changes);
    return out;
  }

  // The workbook shown as `lines` (#local from then on): read again from its
  // text with no command running, on the sheet this person was on, its
  // selection kept.
  async #show(lines: Map<string, string>): Promise<void> {
    await this.#cmds.hold(() => this.#reread(lines));
    this.onShown();
  }

  // #show's work, inside hold().
  async #reread(lines: Map<string, string>): Promise<void> {
    const sheet = this.#wb.active, selection = this.#wb.selection;
    this.#local = lines;
    const o = await this.#cmds.runHeld("file.importText", { text: textOfLines(lines) });
    if (!o.ok) this.log(`team: the workbook could not be read back: ${o.message}`);
    if (this.#wb.sheetNames().includes(sheet)) await this.#cmds.runHeld("sheet.activate", { name: sheet });
    this.#wb.selection = selection;
  }

  // The keys others changed, set in the workbook here when every one of them
  // is a plain cell edit: a cell's line that is its input alone (or no line),
  // as the workbook shows it and as it is to show it (the server's, with this
  // person's edits on their way over it), on a sheet with no filter or
  // slicer (whose rows a value hides), the workbook calculating
  // automatically. True when done (#local follows); false, with nothing
  // changed, when the workbook is to be read again from its text instead.
  // Inside hold().
  async #patched(keys: ReadonlySet<string>): Promise<boolean> {
    const wb = this.#wb;
    if (wb.calculation.manual) return false;
    const bySheet = new Map<string, [string, string][]>(), lines: [string, string][] = [];
    for (const key of keys) {
      const want = this.#wanted(key), had = this.#local.get(key) ?? "";
      if (want === had) continue;
      const tab = key.indexOf("\t"), cell = key.slice(tab + 1);
      if (!CELL.test(cell) || !plainLine(had, cell) || !plainLine(want, cell)) return false;
      const name = unfield(key.slice(0, tab)), page = wb.page(name);
      if (!page || page.filter || page.slicers.length) return false;
      const entries = bySheet.get(name) ?? [];
      entries.push([cell, want === "" ? "" : unfield(want.slice(cell.length + 1))]);
      bySheet.set(name, entries);
      lines.push([key, want]);
    }
    for (const [name, entries] of bySheet) await wb.page(name)!.sheet.setMany(entries);
    if (bySheet.size) {
      await wb.settle();
      if (wb.checks.length) await wb.runChecks();
    }
    for (const [key, line] of lines) {
      if (line === "") this.#local.delete(key);
      else this.#local.set(key, line);
    }
    return true;
  }

  // The line `key` is to show: the server's, with this person's edits on their way over it.
  #wanted(key: string): string {
    let line = this.#lines.get(key) ?? "";
    for (const p of this.#pending) for (const c of p.changes) if (c.key === key) line = c.now;
    return line;
  }

  #wire(op: Op, base: number): object {
    return { id: op.id, base, cmd: op.cmd, structure: op.structure, ...(op.moves ? { moves: op.moves } : {}), changes: op.changes.map((c) => [c.key, c.was, c.now]) };
  }

  #id(): string { return `${this.#me}-${Date.now().toString(36)}-${(++opSeq).toString(36)}-${Math.floor(Math.random() * 1e9).toString(36)}`; }

  #why(a: Answer): string {
    if (a.status === 0) return a.error || "no answer";
    try { return JSON.parse(a.text).error ?? `HTTP ${a.status}`; } catch { return `HTTP ${a.status}`; }
  }

  #say(s: string): void {
    if (s) this.status = s;
    this.onChange();
  }

  // The last refusal, in words, until this person's next edit ("" when none).
  get notice(): string { return this.#notice; }
}

// A cell's name (a key's part after its sheet), and a line that is a cell's
// input alone: no look, note or rule beside it (no third field), or no line.
const CELL = /^[A-Z]{1,3}[0-9]{1,7}$/;
const plainLine = (line: string, cell: string): boolean => line === "" || (line.startsWith(`${cell}\t`) && line.indexOf("\t", cell.length + 1) < 0);

// A key as a person reads it: "Sheet1!B2", "Sheet1 names QTY", "the workbook's formulas".
export function describeKey(key: string): string {
  const [sheet, part, entry] = key.split("\t");
  if (!part) return sheet;
  if (!part.startsWith("@")) return `${sheet}!${part}`;
  const what = part.slice(1).replace(/\[\]$/, "");
  return `${sheet ? `${sheet} ` : "the workbook's "}${what}${entry ? ` ${entry}` : ""}`;
}

// A command as a person reads it: a cell set as "B2 = 5", any other as its line.
export function describeCmd(cmd: string): string {
  const { id, params } = parseLine(cmd);
  if (id === "cell.set" && params.cell !== undefined && Object.keys(params).length === 2) return `${params.cell} = ${params.input ?? ""}`;
  if (cmd.startsWith("Undo ")) return `Undo ${describeCmd(cmd.slice(5))}`;
  return cmd;
}
