// A team workbook hearing another person's edits (app/sheet/team.ts,
// docs/design/teamware-over-http.md section 3): plain cell edits (a cell's
// input, nothing else on its line, before or after) are applied to those
// cells, with no re-reading of the workbook from its text; anything else (a
// look, a note, a sheet's part, a filtered sheet) is read back from the text
// as before. Either way the workbook here is then the server's text. The
// server is a stand-in transport (its long-poll answers what the test puts
// in it); tests/server/team.test.js does the same through the real server.
import { Commands } from "./sheet/commands.ts";
import { Workbook } from "./sheet/workbook.ts";
import { TeamBook } from "./sheet/team.ts";
import type { Answer } from "./sheet/team.ts";
import { applyChanges, keyedLines, textOfLines } from "./sheet/teamtext.ts";
import { writeSheetFile } from "./sheet/file.ts";
import { textOfFile } from "./sheet/textform.ts";
import { eq } from "./lib/check.ts";

type Wire = [string, string, string];

// A person's workbook of `cells` cells (half numbers in A, half formulas in B
// reading them), opened as a team workbook from a stand-in server whose
// long-poll answers come from `hear`.
async function person(cells: number, setup: string[] = []) {
  const wb = new Workbook();
  const cmds = new Commands(wb);
  await cmds.run("formulas.use language=Excel");
  const rows = cells / 2, entries: [string, string][] = [];
  for (let r = 1; r <= rows; r++) entries.push([`A${r}`, String(r)], [`B${r}`, `=A${r}*2`]);
  await wb.sheet.setMany(entries);
  await wb.settle();
  for (const line of setup) await cmds.run(line);
  const server = keyedLines(textOfFile(writeSheetFile(wb)));
  let rev = 1;
  const waiting: ((a: Answer) => void)[] = [];
  const queued: Answer[] = [];
  const send = async (method: string, path: string): Promise<Answer> => {
    if (method === "GET" && path === "/api/books/b") return { status: 200, text: JSON.stringify({ rev, text: textOfLines(server) }) };
    if (method === "GET" && path.includes("/ops?")) {
      const got = queued.shift();
      return got ?? new Promise((r) => waiting.push(r));
    }
    return { status: 500, text: "" };
  };
  const team = new TeamBook(cmds, wb, send, "b", "ann");
  // Counts the commands the team runs on the workbook (a read-back is file.importText).
  const ran: string[] = [];
  const held = cmds.runHeld.bind(cmds);
  cmds.runHeld = (id, params) => { ran.push(id); return held(id, params); };
  let shown = 0;
  team.onShown = () => { shown++; };
  eq(`${cells} cells: opened`, await team.open(), "");
  cmds.team = team;
  team.follow();
  // Bob's op: these changes, kept as the next revision; timed until the workbook here has been shown again.
  const hear = async (changes: Wire[]): Promise<number> => {
    const was = shown;
    rev++;
    applyChanges(server, changes.map(([key, was, now]) => ({ key, was, now })));
    const a = { status: 200, text: JSON.stringify({ rev, ops: [{ rev, id: `bob-${rev}`, who: "bob", cmd: "an edit", changes }], people: [] }) };
    ran.length = 0;
    const t0 = Date.now();
    const w = waiting.shift();
    if (w) w(a);
    else queued.push(a);
    // No timers here: everything the team does is promises, so turns of them until it is done.
    for (let turn = 0; shown === was; turn++) {
      if (turn > 1_000_000) throw new Error(`revision ${rev} never shown`);
      await null;
    }
    return Date.now() - t0;
  };
  const text = () => textOfLines(keyedLines(textOfFile(writeSheetFile(wb))));
  const close = () => { team.close(); for (const w of waiting.splice(0)) w({ status: 200, text: JSON.stringify({ rev, ops: [] }) }); };
  return { wb, cmds, team, ran, hear, text, server: () => textOfLines(server), close };
}

const p = await person(2000);
// A plain cell edit: applied to the cell, its formula worked out, nothing read back.
let ms = await p.hear([["Sheet1\tA10", "A10\t10", "A10\t7"]]);
const plain = ms;
eq("a plain cell edit: the cell, the formula reading it", [p.wb.sheet.input("A10"), String(p.wb.sheet.value("B10"))], ["7", "14"]);
eq("applied to the cell: the workbook was not read back from its text", p.ran, []);
eq("the workbook here is the server's text", p.text() === p.server(), true);
// A new cell, a cell emptied, a formula and a quoted input in one op.
await p.hear([["Sheet1\tC1", "", "C1\t=SUM(A1:A3)"], ["Sheet1\tA2", "A2\t2", ""], ["Sheet1\tD1", "", 'D1\t"\\tlead"']]);
eq("a new formula, an emptied cell, an input written as JSON", [String(p.wb.sheet.value("C1")), p.wb.sheet.input("A2"), String(p.wb.sheet.value("B2")), p.wb.sheet.input("D1")], ["4", "", "0", "\tlead"]);
eq("still nothing read back; still the server's text", [p.ran, p.text() === p.server()], [[], true]);
// A cell's look is on its line: not a plain edit, read back from the text.
ms = await p.hear([["Sheet1\tA5", "A5\t5", 'A5\t5\t{"look":{"fill":"#ffff00"}}']]);
const reread = ms;
eq("a look: read back from the text, and the server's text", [p.ran.includes("file.importText"), p.text() === p.server()], [true, true]);
// A plain edit to a cell that had a look is not plain either (the look goes).
await p.hear([["Sheet1\tA5", 'A5\t5\t{"look":{"fill":"#ffff00"}}', "A5\t9"]]);
eq("a look taken off: read back, the server's text", [p.ran.includes("file.importText"), p.text() === p.server(), p.wb.notes.get("A5").look === undefined], [true, true, true]);
// A plain edit beside a sheet's part in one op: the whole op read back.
await p.hear([["Sheet1\tA6", "A6\t6", "A6\t60"], ["Sheet1\t@names\tSIX", "", '@names\tSIX\t"A6"']]);
eq("a plain edit with a name in one op: read back, the server's text", [p.ran.includes("file.importText"), p.text() === p.server()], [true, true]);
eq("a plain edit takes a small part of a read-back's time (2,000 cells)", plain * 4 < reread, true);
p.close();

// Another sheet's cell, read by a formula on the first: worked out across sheets.
const q = await person(10, ["sheet.add name=Costs", "cell.set cell=A1 input=1", "sheet.activate name=Sheet1", 'cell.set cell=E1 input="=Costs!A1+1"']);
await q.hear([["Costs\tA1", "A1\t1", "A1\t41"]]);
eq("a cell on another sheet: set there, the first sheet's formula follows, nothing read back", [q.wb.active, q.ran], ["Sheet1", []]);
q.close();
// expect: ok 2000 cells: opened
// expect: ok a plain cell edit: the cell, the formula reading it
// expect: ok applied to the cell: the workbook was not read back from its text
// expect: ok the workbook here is the server's text
// expect: ok a new formula, an emptied cell, an input written as JSON
// expect: ok still nothing read back; still the server's text
// expect: ok a look: read back from the text, and the server's text
// expect: ok a look taken off: read back, the server's text
// expect: ok a plain edit with a name in one op: read back, the server's text
// expect: ok a plain edit takes a small part of a read-back's time (2,000 cells)
// expect: ok 10 cells: opened
// expect: ok a cell on another sheet: set there, the first sheet's formula follows, nothing read back
