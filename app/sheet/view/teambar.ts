// The team line (docs/design/teamware-over-http.md): on a page that came
// from a sheet-server (http://<server>/sheet?book=<name>), this workbook is
// the team's. The line says the workbook, its revision, and what happened
// (a refusal, in words, stays until this person's next edit), and who else
// has it open and where; the first time, it asks for this person's token,
// which the page keeps in its origin's storage and sends itself.
import type { SheetView } from "./view.ts";
import { TeamBook, describeCmd, describeKey, pageTransport } from "../team.ts";
import type { Changed } from "../team.ts";
import { field } from "../textform.ts";

const TOKEN = "team-token";

// The team workbook a page's address names: its ?book=, on an http(s) page
// (which reaches its own server with no seek). Null for any other.
export function teamBookOf(url: string): string | null {
  if (!/^https?:\/\//.test(url)) return null;
  const m = /[?&]book=([A-Za-z0-9_-]{1,64})(?:&|#|$)/.exec(url);
  return m ? m[1] : null;
}

export function teamBar(v: SheetView, book: string): void {
  const line = state(`Team workbook ${book}: connecting`);
  const here = state("");
  const notice = state("");
  let field_ = 0;
  // The team line, wrapped at the window's width (fit, below): the workbook
  // and its revision; who else is here on a line of its own under it (when
  // anyone is). A wrapped text measures its height in a column, not in a row,
  // so each is a line of the page's column.
  const lineText = bind(ui.text_wrapped("", 300), computed(line, () => `Team: ${line.value}`));
  const hereText = bind(ui.text_wrapped("", 300), here);
  ui.set_visible(hereText, false);
  // A refusal, in words, on a line of its own until this person's next edit.
  const told = bind(ui.text_wrapped("", 300), notice);
  ui.set_visible(told, false);
  // Each history line too, at the width the window last had.
  let wide = 300;
  const fit = (w: number): void => {
    // The page's margins and a scroll bar's room.
    const room = Math.max(200, w - 32);
    for (const t of [lineText, hereText, told]) ui.set_width(t, room);
    wide = room;
  };
  // The page's one resize handler (ui.on_resize): only a team page has this bar.
  ui.on_resize((w) => fit(w));
  // History: who changed the selected cell, and any revision as a workbook of
  // its own beside this one, in the read view.
  const changes = state<string[]>([]);
  let revField = 0;
  const past = ui.hstack(6, () => {
    v.btn("Who changed this cell", async () => {
      const team = v.team;
      if (!team) return;
      const cell = v.here(), got = await team.history(`${field(v.wb.active)}\t${cell}`);
      if (typeof got === "string") { changes.set([`History of ${cell}: ${got}`]); return; }
      const shown = (line: string) => (line === "" ? "(empty)" : line.split("\t")[1] ?? "");
      // A change, or a move that brought the cell here (an insert, a sort ...): where it was before.
      const what = (h: Changed) => (h.moved === undefined ? `${shown(h.now)}${h.was === "" ? "" : ` (was ${shown(h.was)})`}`
        : h.moved === "" ? `begins here (${describeCmd(h.cmd)})` : `moved here from ${h.moved} (${describeCmd(h.cmd)})`);
      changes.set(got.length ? [`${cell}, oldest first:`, ...got.map((h) => `revision ${h.rev}, ${h.who}, ${new Date(h.at).toTimeString().slice(0, 5)}: ${what(h)}`)]
        : [`${cell} has not been changed since the workbook was made`]);
      print(`sheet: history of ${cell}: ${got.length} change${got.length === 1 ? "" : "s"}`);
    });
    revField = ui.textfield("revision", () => {});
    ui.a11y_label(revField, "revision to look at");
    v.btn("Look at revision", async () => {
      const team = v.team, rev = Number(ui.get_text(revField).trim());
      if (!team || !Number.isInteger(rev) || rev < 1) return;
      const text = await team.textAt(rev);
      if (text === null) return;
      // A workbook of its own, beside the team one, in the read view.
      await v.run("book.new", { name: `${book} at revision ${rev}` });
      const o = await v.cmds.execute("file.importText", { text });
      v.wb.name = `${book} at revision ${rev}`;
      await v.run("view.editMode", { on: "0" });
      print(`sheet: ${book} at revision ${rev}: ${o.message}, read view`);
    });
  });
  ui.set_visible(past, false);
  each(changes, (l: string) => l, (l: string) => ui.text_wrapped(l, wide));
  const row = ui.hstack(6, () => {
    field_ = ui.textfield("your team token (from whoever runs the server)", () => {});
    ui.a11y_label(field_, "your team token");
    v.btn("Sign in", () => signIn(ui.get_text(field_).trim()));
  });
  ui.set_visible(row, false);

  const signIn = async (token: string): Promise<void> => {
    if (!token) return;
    const send = pageTransport(token);
    const me = await send("GET", "/api/me");
    if (me.status !== 200) {
      line.set(me.status === 401 ? "this server does not know that token: ask for yours" : `cannot reach the server (${me.error || `HTTP ${me.status}`})`);
      ui.set_visible(row, true);
      return;
    }
    storage.set(TOKEN, token);
    ui.set_visible(row, false);
    const name = String(JSON.parse(me.text).name);
    const team = new TeamBook(v.cmds, v.wb, send, book, name);
    team.log = (l) => print(`sheet: ${l}`);
    team.where = () => `${field(v.wb.active)}\t${v.address.value}`;
    team.onChange = () => {
      line.set(`${team.status}${team.waiting ? ` (${team.waiting} of your edits on the way)` : ""}`);
      if (notice.value !== team.notice) { notice.set(team.notice); ui.set_visible(told, team.notice !== ""); }
      here.set(team.people.length ? `Here: ${team.people.map((p) => `${p.name}${p.cell ? ` on ${describeKey(p.cell)}` : ""}`).join(", ")}` : "");
      ui.set_visible(hereText, here.value !== "");
    };
    let shown = false;
    // The workbook read again: the grid and the panels show it.
    team.onShown = () => {
      team.onChange();
      if (shown) { v.refresh(); if (v.grid) ui.datagrid_refresh(v.grid); }
    };
    const why = await team.open(true);
    if (why) { line.set(why); return; }
    shown = true;
    v.cmds.team = team;
    v.team = team;
    ui.set_visible(past, true);
    v.refresh();
    if (v.grid) ui.datagrid_refresh(v.grid);
    print(`sheet: team workbook ${book} open as ${name}, revision ${team.rev}`);
    team.follow();
  };

  const kept = storage.get(TOKEN);
  if (kept) void signIn(kept);
  else {
    line.set(`Team workbook ${book}: sign in with your token`);
    ui.set_visible(row, true);
  }
}
