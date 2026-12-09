# Teamware over HTTP: one workbook, a small team, one in-house server

Status: built, 2026-11-19 (slices 1 to 4). Written before the build as the
design; section 8 says what was built, what was measured and where it
differs.

Paul's brief: "Getting something like Spreadsheet to work over http would be
great. Sure it's not a google-sheets but for in-house teamware it could be
great, especially with creativeness around data-at-rest in a backend."

The aim: a small team (two to twenty people) each opens the same workbook
from their own sae, served by one server on the team's network, and sees
each other's edits within a second. Not character-by-character co-editing:
an edit is a whole command (a cell set, a fill, a format, a sort). Honest
about concurrency: no edit is ever silently lost; when two people change the
same thing, the second is told, plainly, and shown what won. And the
workbook lives on the server's disk in a form an ops person trusts and a
team can read with ordinary tools.

## 1. Where the spreadsheet runs: browser mode

**Decision: browser mode.** The server serves the app's own pages
(`app/sheet.ts` and its modules, unchanged and not forked) and the workbook
API from one origin. Each person runs `sae http://teamserver:8390/sheet?book=budget`.
The model (workbook, both formula languages, every command) runs in each
person's sae, as it does today; the server holds the truth (the operation
log) and never runs the model.

Why not app mode pointed at a server:

- App mode reaches a server only through `app.json`'s `capabilities.http`,
  a fixed list of URL prefixes in the bundle. Every team's server has its
  own address, so each team would edit the bundle's manifest, which is what
  the installer was shown and (once signing lands, roadmap 2.3) what is
  signed. Browser mode needs no grant: a page reaches its own origin by
  construction.
- Browser mode's rules are what a team server wants: same-origin by
  construction, no ambient credentials (no cookie jar; the page keeps its
  token in per-origin `storage` and sends it itself, so CSRF cannot exist),
  no `fs`, no `shell`.

What the app uses today that browser mode does not allow, measured by
loading `/sheet` from a page server in browser mode (`SAE_NO_WINDOW=1`,
sae 9c70240, 2026-11-19: it loads and runs, 0.41 s, within the 32 MB heap):

| The app uses | In browser mode | Effect on the team sheet |
|---|---|---|
| `documents` (open/save files the person picks) | absent | Open/Save/Export to a local file are unavailable; the server is where the workbook lives, and its exports (section 4) are where an `.xlsx` comes from |
| `fs` (`$APPDATA/versions.git`, the version repository) | absent | the version panel says so; the operation log is the history instead (section 4) |
| `bus` (control bus) | absent | REXX and MCP drive the app, not the team page |
| `shell.open`, `printing` | absent | links and printing unavailable |
| the menu bar | absent ("only an installed app has a menu bar") | the toolbar and panels do everything the menus do |
| a 512 MB heap (`app.json` `memory`) | 32 MB per page | fine for team-sized workbooks (thousands of cells); a large one would not fit: **decision P1** |

Every one of these is already declared `"seeks ..., reduced functionality
without"` at the top of `app/sheet.ts`, so the page loads without them. The
team code needs no seek of its own: it reaches only its own origin's API,
which a sae page does without asking, and it is on only when the page came
from an `http(s)` origin (an installed app's `app:/` pages have none, so
the team code stays off there).

The team code is one module, `app/sheet/team.ts` (the client: sign in, open,
send, follow), and one pure module, `app/sheet/teamtext.ts` (the keyed text
and its deltas, section 2), both tested headless. `sheet.ts` turns team mode
on when the page came from an `http(s)` origin with `?book=` in its URL.

## 2. The unit of change: a command and the lines it changed

Every user action is already a command with an id and string parameters
(`commands.ts`), and the workbook already has a canonical text form
(`textform.ts`: one cell per line, a sheet's names, rules and settings an
entry per line, keys sorted, built for diffing and kept in git by
`gitstore.ts`). An operation is both:

```json
{"id":"7f3c...","base":41,"cmd":"cell.set cell=B2 input=5",
 "structure":[],
 "del":[["Sheet1\tB2","B2\t4"]],
 "put":[["Sheet1\tB2","B2\t5"]]}
```

- `cmd` is the command line the person ran, with the parameters as the
  command resolved them (`Outcome.resolved`: a default taken from the
  selection made explicit), as Record Macro keeps it. It is for people: the
  history panel says "Ann: Set B2 to 5". Replaying it is not how others
  apply the op, because a command can read state that is the author's alone
  (`edit.paste` pastes the author's clipboard; Ctrl+; types the author's
  clock), and a command run on a newer workbook than its author saw can
  read cells someone else has since changed.
- `del` and `put` are the lines of the text form the command changed, each
  under its key, with the line as it was and as it became. A key is the
  sheet and the cell (`Sheet1\tB2`), the sheet and the entry
  (`Sheet1\t@names\tQTY`), a whole list of a sheet (`Sheet1\t@rules[]`, its
  elements in order), a workbook setting (`\t@formulas`), or the order of
  the sheets (`\t@sheet`). This is what everyone applies, so every sae and
  the server fold the same deltas and cannot drift apart.
- The client works the delta out by writing its workbook as text before and
  after the command (measured headless on the Mac: 8 ms at 500 cells, 44 ms
  at 2,000, 120 ms at 5,000), and keeps the last text so a command costs one
  write.
- `structure` names the sheets whose shape the command changed: rows or
  columns inserted, deleted or moved, a sort, a cut and paste (`rows.insert`,
  `rows.delete`, `columns.insert`, `columns.delete`, `columns.move`,
  `data.sort*`, `table.sort`, `data.subtotal`, `data.removeDuplicates`,
  `edit.paste` of a cut).
- `moves` (since 2026-12-09, only when there are any) lists the structural
  edits the command made, in order, each on its sheet, as data
  (`app/sheet/moves.ts`: rows or columns inserted, deleted or swapped, a
  block moved by a cut and paste, a rectangle's rows put in a sort's
  order), told by the commands as they move cells (`Workbook.onMove`). The
  server keeps them as sent; a cell's history follows them (section 8).
- `id` is made by the client, so a retried post (an answer lost on the way
  back) is recognised and answered with the revision it already has,
  never appended twice.

The server adds `rev` (its order), `who` (from the token, never from the
client) and `at` (its clock).

Only commands whose effect is `edit` are sent. `view` commands (selection,
zoom, the panel shown) stay each person's own; `query` changes nothing;
`external` commands that would replace the workbook (`file.open`,
`file.importText`, `version.restore`) are refused in a team workbook with a
message saying so.

## 3. Concurrency: compare-and-set on lines, a server-ordered log

The server keeps one ordered log per workbook and the workbook's keyed text
at its head. An op made against revision N is accepted when, for every key
it touches, the server's line now is the line the op says it was (`del`),
and no op after N changed the shape of a sheet the op touches (or, for a
structural op, touched that sheet at all). Then it is appended as revision
head+1, durable on disk before the answer goes back. Otherwise it is
refused, `409`, naming the first key in conflict and who changed it, when,
in which revision, with what command.

This is compare-and-set per line, which needs no merge logic and no model
on the server, and is simple to state:

| Two edits from the same starting revision | Result |
|---|---|
| different cells, entries or settings | both kept, in the server's order (the second is "rebased": its lines are applied on the newer text, which is safe because no line of it changed) |
| the same cell (its input, look, note, validation: all on its one line) | the second refused |
| the same named range, macro, style, or workbook setting | the second refused |
| two changes to a sheet's list of conditional-format rules, charts, merges, tables, drawings ... (a list is one key) | the second refused |
| a structural change (insert/delete/move rows or columns, sort, cut and paste) and any other change to the same sheet | the second refused |
| two sheets added, renamed, moved or deleted (the order of sheets is one key) | the second refused |
| an edit to a cell a formula reads, and an edit to the formula | both kept; the formula is worked out again on every sae, as in any spreadsheet |

What the person sees when theirs is refused: their sae had already shown
the edit (it applies locally first), so it puts back the server's workbook
and says so in the team line above the grid, in words:

> Not kept: your Set B2 to 5. Ann changed Sheet1!B2 at 14:02 (revision 41)
> after you began; the sheet shows Ann's now. Make your change again to
> replace it.

Edits made after the refused one, still waiting to be sent, were made on
top of it and are dropped with it; the line says how many.

**Undo in a team workbook** takes back the person's own last kept edit, as
a new op whose lines are that edit's lines swapped (`put` becomes `del`). The
same compare-and-set applies: if someone has since changed one of those
cells, the undo is refused and says whose change it would overwrite. Redo
sends the edit again. (The app's own undo stack holds whole-workbook steps
that include other people's edits, so it is not used in team mode.)

**Hearing others' edits: long-poll.** `GET /api/books/<b>/ops?since=N&wait=10`
answers at once with every op after N, or holds the request until one
arrives or ten seconds pass. Measured before choosing (section 8 has the
numbers): Aether's HTTP server runs each request on a worker thread (cores ×
2, `AETHER_HTTP_WORKERS` to raise it), so a held poll costs a thread and
nothing else, and SSE would cost the same; sae's page `http` delivers a
response whole, so SSE would need a new streaming page API, while a
long-poll is an ordinary request. sae ran each request on one of four fetcher
actors, and a blocking call on an actor holds its scheduler core, so a held
poll delayed other requests for up to its wait; sae is changed to give each
request's call a thread of its own (section 8).

A remote op is applied to the person's workbook by patching its text and
reading the workbook back from the text (`file.importText`'s path: 46 ms at
2,000 cells on the Mac), keeping the sheet they are on and their selection;
an op that only sets plain cell inputs is applied to those cells directly,
without the reread.

## 4. Data at rest: a directory per workbook, an append-only log as the record

```
<data>/
  people                 one line per person: name, a tab, the SHA-256 of their token
  books/<book>/
    ops.log              the record: one JSON object per line, one op per line, append-only
    snapshots/r00000500.sheet.txt   the workbook's text at revision 500 (every 500 ops, and at shutdown)
    head.sheet.txt       the workbook's text now (rewritten with each snapshot)
    checkpoints/<label>.sheet.txt   named checkpoints: the text at a revision, named by a person
```

- **The log is the primary record.** Every op ever accepted, with who, when,
  against which revision and the command in words. It gives the audit trail
  ("who changed this cell, and when": every op that touched its key), time
  travel (the workbook at any revision: the nearest snapshot at or before it,
  plus the ops after), undo across sessions, and replay as a test (the
  server's text after folding the log must equal what each sae shows).
  Revision 1 is the workbook's creation: a `put` of every line of its
  starting text (empty, or a text the creator uploads).
- **Crash safety.** An op is written and `fsync`ed before it is
  acknowledged, so an acknowledged edit survives a power cut. A line is
  written whole with its trailing newline; at open, a last line with no
  newline or that does not parse is a torn write from a crash: it is cut off
  (the file truncated to the last whole line) and the server says so on its
  console. Nothing torn was ever acknowledged, so nothing acknowledged is
  lost. Snapshots and `head.sheet.txt` are written to a temporary file,
  `fsync`ed and renamed into place, so a crash leaves the old one or the new
  one, never half; and they are only a cache: deleted, they are rebuilt from
  the log.
- **Never trapped.** The snapshots are the app's documented text form,
  which the app opens (`IMPORTTEXT`, `file.importText`) and `git diff` reads
  cell by cell; the log is JSON lines, which `jq`, `grep` and any script
  read. Exports in other tools' formats (an `.xlsx` through the app's own
  writer, a CSV of values per sheet for BI tools) need the model, which the
  server does not run: they are a later slice, made by a headless sae the
  server drives over its control channel (sae's `docs/app-backend.md`), not
  by a second implementation of the spreadsheet.
- **Plain enough to back up and version.** A workbook is a directory of
  text files: `rsync` it, put it in git (the snapshots diff by cell), or
  copy one out to take a workbook to another server. No database to
  administer.
- **Named checkpoints** ("before the Q3 numbers") are the text at a
  revision, kept under the name; the log still has everything after.

Not done in v1: attachments (the app keeps pictures inside the workbook's
text as base64; content-addressing them is the obvious next step if
workbooks with pictures get large), compaction of a long log (the
snapshots keep opening fast; the log is kept whole on purpose).

## 5. Who are you

No ambient credentials. The server's `people` file has a line per person:
their name and the SHA-256 of a token. `sheet-server add-person <data> ann`
makes a random token, writes the line and prints the token once; the person
pastes it into the team line's sign-in field the first time, and the page
keeps it in its origin's `storage` and sends it as `Authorization: Bearer`
on each request it makes. The server knows who made each op from the
token, never from what the client says. Removing the line revokes it (`sheet-server remove-person <data> ann`
does, and the running server refuses the token from its next request).

Presence comes cheaply with the long-poll: each poll carries the cell the
person is on, and each answer lists who polled in the last 30 seconds and
where they are, which the team line shows ("Ann on B4, Bob on Costs!C9").

v1 serves plain `http:` on the team's network. Aether's server terminates
TLS (`server_set_tls`), and the server takes a certificate and key when
given them; sae refuses an `https:` page that fetches `http:`, so the two
are never mixed.

## 6. The server

`server/sheetserver.ae`, one Aether program built with `ae build` like
sae's tools: `sheet-server <data-dir> <app-dir> [port]`. It serves the
app's pages (`/sheet`, its modules) from `<app-dir>` and the workbook API
under `/api` from one origin.

No global mutable state: a `Library` holds the data directory and the open
workbooks; each `Book` holds its own revision, keyed text, per-key last
writer, and log file. Handlers run on several worker threads at once, and
Aether has no mutex in std, so all of a library's state is owned by one
actor (`LibraryActor`) and handlers ask it (`library ? Append {...}`); the
actor serialises every change to every workbook, which for an in-house
team is far below its capacity (an op costs an `fsync`). Long-polls wait
outside the actor, watching the book's revision through a `std.sync` atomic
cell, and ask the actor only when there is something new.

API (JSON; every `/api` request but `GET /api/info` needs the bearer token):

| Request | Answer |
|---|---|
| `GET /api/me` | `{name}` |
| `GET /api/books` | `[{name, rev}]` |
| `POST /api/books/<b>` (body: a workbook text, or empty) | `{rev}`; `409` if it exists |
| `GET /api/books/<b>` | `{rev, text}`: the workbook now |
| `GET /api/books/<b>/ops?since=N&wait=S&cell=K` | `{rev, ops, people}`, held up to S seconds (at most 10) when nothing is new |
| `POST /api/books/<b>/ops` (an op) | `{rev}`, or `409 {conflict: {key, who, at, rev, cmd}}` |
| `GET /api/books/<b>/text?rev=R` | the workbook's text at revision R |
| `GET /api/books/<b>/history?key=K` | every op that changed key K: `[{rev, who, at, cmd, was, now}]` |
| `GET /api/books/<b>/moves` | every op that moved cells: `[{rev, who, at, cmd, moves}]` |
| `POST /api/books/<b>/checkpoints/<label>` | `{rev}` |
| `GET /api/books/<b>/export?format=xlsx\|csv[&sheet=S][&rev=R]` | the workbook (at R, else now) as an `.xlsx`, or a sheet's values as CSV (the first sheet's without S), made by the app in a headless sae (P5) |

## 7. Decisions for Paul

**Decided 2026-12-09: Paul accepted all six as recommended below.**

- P1: the person grants an origin more memory, asked once, the answer kept
  per origin in sae's own settings.
- P2: plain HTTP for v1; TLS when the server is given a certificate.
- P3: team undo takes back the person's own last kept edit, refused when
  anyone else has changed those lines since. An undo (or redo) of a
  structural op carries the op's `structure`, so a concurrent edit to that
  sheet is refused against it as against the op itself.
- P4: conservative: a structural op and any concurrent edit to its sheet
  conflict; nothing is shifted.
- P5: exports (xlsx, a values CSV per sheet) made by a headless sae the
  server drives, no second implementation.
- P6: a token per person, hashed in the server's `people` file.

The options as they were put:

- **P1. A bigger heap for a team page.** Browser pages get 32 MB; the app
  asks 512. Team-sized workbooks fit; a 100,000-cell one would not. sae's
  roadmap lists "a per-origin memory budget" as to do; a team server is the
  first page that wants one. Options: the person grants an origin more
  (asked once, kept in sae's own settings), or a server's answer asks for it
  (refused above a cap). Not built.
- **P2. Plain http on the team's network for v1**, TLS when given a
  certificate. A team that wants TLS without managing certificates would
  need something more (a self-signed certificate pinned on first use is the
  web's mistake; better not).
- **P3. Undo in team mode is "take back my last kept edit"**, refused when
  someone has changed those cells since. The alternative (undo applies
  over others' later edits) loses their work silently.
- **P4. Structural conflicts are conservative**: a sort or row insert and
  any concurrent edit to that sheet, from the same starting revision,
  conflict, even when they would have composed (an edit far below an
  inserted row could be shifted down instead). Shifting is possible later
  (the app already rewrites addresses for inserts in `shift.ts`); refusing is
  easy to explain and never wrong.
- **P5. Exports** (xlsx, values CSV) made by a headless sae the server
  drives, rather than any second implementation; a later slice.
- **P6. Tokens per person in a file**, no passwords, no accounts service.
  Enough for in-house; a directory (LDAP, OIDC) is a later question.

## 8. As built (2026-11-19)

Slices, each committed with its tests:

1. **The server** (`server/sheetserver.ae`, about 1,000 lines of Aether): the
   directory layout of section 4, the API of section 6, compare-and-set and
   the shape check of section 3, ops kept once by id, presence from the polls.
   `tests/server/server.test.js` runs the real binary over real HTTP on real
   files; each guard (compare-and-set, the torn-line cut, de-duplication,
   the shape check) was taken out in turn and its test failed.
2. **The page** (`app/sheet/team.ts`, `teamtext.ts`, `view/teambar.ts`, and
   `Commands.team` in `commands.ts`): browser mode, as section 1 chose; no
   page or model forked. `tests/server/team.test.js` runs two people's real
   Workbook and Commands on node through the real server. sae grew one thing
   (below).
3. **Two sae on one workbook** (`tests/specs/spec_team.ae`, run by
   `spec_team.sh`): two sae-drivers on cachyos (Xvfb), signing in, edits
   both ways, presence, a true conflict and what the person sees, undo, a row
   insert, history and an earlier revision; screenshots of both windows at
   each step under `target/spec-team/shots/`.
4. **History in the page**: "Who changed this cell" (every kept change to the
   selected address, oldest first) and "Look at revision" (the workbook at any
   revision, opened beside the team one in the read view).

Measured:

- Long-poll: an op reached the other person's poll 12 to 26 ms after it was
  kept (Mac, server tests), and the other person's workbook 105 to 128 ms
  after the edit (node, two models through the server: the poll, the
  re-read of the workbook from its text, the recalculation).
- Writing the workbook's text, which each local edit costs: 8 ms at 500
  cells, 44 ms at 2,000, 120 ms at 5,000 (Mac, sae's QuickJS); reading it
  back, which each of someone else's edits costs: 10, 46, 124 ms.
- Durability under SIGKILL: 5,751 to 7,054 ops acknowledged in 0.7 s by two
  writers, every one of them in the log after a restart (Mac). macOS's
  `fsync` does not force the drive's cache (that needs `F_FULLFSYNC`); on
  Linux it does. A power cut on a Mac server could lose the last
  acknowledged ops; Aether's `std.fs` offers no full sync today.
- sae ran each page request's blocking call on one of four fetcher actors.
  A blocking call on an actor holds its scheduler core, and every actor
  sharing it: on cachyos (4 cores), eight actors each fetching once beside a
  3 s request, one quick request took the full 3001 ms; sae's own spec
  ("a request held open does not hold up the next ones", five quick requests
  beside a 3 s one) showed one taking 3012 ms, and choosing an idle fetcher
  did not help (3013 ms: the core, not the fetcher, was the queue). In
  spec_team, Ann's long-poll answers came only after her own next edit. sae
  now runs each request's call on a thread of its own (std.worker's
  `run_detached`): the spec passes on cachyos (49 of 49 in spec_nav; the
  build without the change fails that one, 3012 ms), and spec_team passes.

Differences from the design:

- **A refusal drops only the refused op.** The design dropped the person's
  later waiting edits with it; that lost a burst of typing for one conflict.
  The later ones are sent as they are, and the server refuses any whose
  lines the refused one had changed.
- **The server opened a workbook by re-reading its whole log** until
  2026-12-09; it opens from the latest snapshot and the log's tail now
  (below).
- **History was by address** until 2026-12-09: a row insert or a sort moved
  cells, and the history of B2 listed what was put at B2, whichever cell that
  was then. It follows the cell now (below).
- **The team line is two lines**: the workbook and its revision (and who is
  here) on one, a refusal on its own line until the person's next edit.
  Since 2026-12-09 who is here has a line of its own too, and each line
  wraps at the window's width (below).
- **Another person's edit re-reads the workbook from its text** (about as long
  as writing it), unless it is plain cell edits (below, 2026-12-09).
- **A command's commands**: a script or macro is one op (the outermost
  command's line, everything it changed).
- **Exports** (P5), **TLS** (P2) and **a bigger heap** (P1) are not built.

Verified on cachyos (Linux, GTK4 under Xvfb, 4 cores): spec_team 8 of 8, on
sae before and after rebasing on main; spraedsheet's whole run-tests.sh with
it (spec_sheet, the app-mode specs, the MCP and CLI tests). With the
long-poll answered promptly, the conflict step had to press both Returns
within a few milliseconds: Bob otherwise heard Ann's B2 before sending his,
and his was rightly kept as a later edit.

Later slices:

- **Plain cell edits set in their cells** (2026-12-09, section 3's fast path):
  when every key others changed is a cell whose line is its input alone (no
  look, note or rule; or no line), before and as it is to show, on a sheet
  with no filter or slicer, the workbook calculating automatically, those
  cells are set (`setMany` per sheet, then `settle`, and the checks if the
  workbook has any) inside `hold()`; anything else reads the workbook back
  from its text as before. Measured headless on the Mac (sae's QuickJS, the
  op heard to the workbook shown, median of 7; half numbers, half formulas
  reading them): a plain edit 12, 50, 130 ms at 500, 2,000, 5,000 cells
  before, 0, 2, 6 ms after; an edit with a note (read back) unchanged, 11,
  48, 128 ms. `tests/headless/sheet_teamapply.ts` (no read-back for plain
  edits, one for each kind that is not, the text equal to the server's) and
  team.test.js's mixed edits (each person's read-backs counted: 1 and 1
  with the change, 6 and 5 without) fail without it.
- **Opening from the latest snapshot and the log's tail** (2026-12-09): the
  newest `snapshots/rNNNNNNNN.sheet.txt` the log reaches (its header names
  the same revision) is read as the workbook's lines, the ops after it are
  folded as before (a torn last line still cut off), and the ops before it
  are kept as their log lines unparsed (`since`, history and the text at a
  revision read them as before). What compare-and-set needs from before the
  snapshot is worked out when an op asks for it: an op made against
  revision `base` folds the ops after `base` into the last-writer, sheet
  and id indexes first (newest first, once), so a retried op is still
  recognised and a sheet reshaped before the snapshot still refuses an op
  made before that; a refusal names the op that last changed the key by
  looking back through the log for it. A snapshot that does not read as
  the text at its revision, or that the log does not reach, is passed over
  (said on the console) and every op is replayed. Named checkpoints are not
  used for opening (their revision is only inside them). The server says
  how it opened, and how long it took, on its console. Measured on the Mac
  (the server's own clock, the log read to the workbook ready; one-cell ops,
  about 180 bytes a line): 5,200 ops 4 ms replayed, 1 ms from the snapshot;
  20,300 ops 15 ms and 3 ms; 100,300 ops (18 MB) 75 ms and 9 ms (what is left
  is reading the log and keeping its lines). server.test.js's long log
  (5,200 ops from two people over HTTP, an early retry, an early last
  writer and an early change of a sheet's shape) is opened both ways and
  must give the same workbook, history and answers; without the folding on
  demand, the retry is refused and the refusal names nobody.
- **History follows a cell through inserts, deletes, moves and sorts**
  (2026-12-09). Each op keeps the structural edits its command made
  (`moves`, section 2: `reshaped` and `rearranging` in commands.ts tell
  `Workbook.onMove`, so a macro's or a subtotal's inserts are there too); a
  team undo keeps its op's moves undone, in reverse, and a redo the undo's
  undone again. "Who changed this cell" asks the server for the ops that
  moved cells (`GET .../moves`), walks back from the newest, working out
  with shift.ts's edits (and sortfind.ts's order for a sort) where the cell
  was before each one that moved it, then lists each address's changes in
  the revisions it was there, and each move as an entry of its own ("moved
  here from B2 (rows.insert at=1 count=1)"; "begins here" for a cell an
  insert made). team.test.js (edit B5 twice, insert a row above, B6's
  history is B5's edits, the insert, then B6's own; a sorted cell back to
  where it was typed; an insert undone) fails without it, by address it gives
  only the insert and the later edit; spec_team asks B3 and B2 after its row
  insert in two sae (cachyos). Ops without moves (logs from before, a
  data.removeDuplicates, which is not one of these edits) are followed by
  address, as before. A team undo of a structural op carries its
  `structure` since P3 was decided (below).
- **The team line on a narrow window** (2026-12-09): it was one text a
  line, cut off at the window's edge (at 800 px a refusal lost its last
  words; at 520 the driver gave it 496 by 18, one line). Now the workbook's
  line, who is here (shown only when someone is) and a refusal are each a
  wrapped text, set to the window's width less the page's margins from the
  page's resize handler (`ui.on_resize`), as are the history's lines. Who
  is here no longer sits at the right of the first line: a wrapped text
  works out its height in a column, not in a row (in an hstack, or
  `ui.wrap`'s flow, GTK measured it at one character a line and the page
  grew hundreds of pixels of gap). spec_team narrows the refused person's
  window to 520 px: the refusal 488 by 54 (three lines) at x 12, the team
  line and who is here inside the window, every word still there; a
  screenshot of it (`3-conflict-narrow-*.png`). Checked on GTK (cachyos)
  only, not on AppKit or Win32.
- **A snapshot at shutdown** (2026-12-09): section 4 said every workbook is
  snapshotted at shutdown, but nothing sent the actor its `Close` and
  SIGTERM ended the process where it stood. The server now serves from a
  thread of its own and waits for SIGTERM or SIGINT (`os.signal_watch`),
  then stops taking requests (a graceful stop of at most a second), has
  the actor snapshot every workbook at its head, and exits 0; the next
  start opens from that snapshot with no ops to fold. Its console lines are
  written unbuffered (`io.stdout_write`), as the process now spends its
  life asleep with stdout a pipe. server.test.js stops it once by each
  signal: on the old code the process died by the signal with no snapshot.
- **P3 and P4 as decided** (2026-12-09): undo was already "take back my
  last kept edit", refused when someone has changed those lines since, and
  structural conflicts already conservative (nothing is shifted). What was
  missing: an undo (or redo) went with no `structure`, so the server did not
  count it as a change of its sheet's shape, and an edit made from before
  it, at an address the undo moved, was kept in the wrong row. The undo now
  carries the `structure` of the op it takes back (a redo, the undo's).
  team.test.js: Ann inserts a row, Bob hears it, Ann undoes it while Bob has
  not heard, Bob types A9: refused, "ann changed the shape of Sheet1 (Undo
  rows.insert ...)"; on the old code it was kept.
- **P6 as decided** (2026-12-09): tokens per person were already the
  `people` file (a name and the SHA-256 of the token a line, the token
  printed once by `add-person`). Added `remove-person`, so revoking is not
  an edit by hand; the server reads the file on each request, so the token
  is refused at once. server.test.js: the file holds hashes only, a second
  token for a person is refused while they have one, a removed token is
  refused by the running server, a new one works and the old stays refused.
- **P2 as decided** (2026-12-09): `sheet-server serve <data> <app> <port>
  <cert.pem> <key.pem>` terminates TLS (`http.server_set_tls`): the API and
  the pages over https, nothing over plain http on that port; a pair that
  does not load stops the server at start, saying why. Without the pair it
  serves plain http, as v1 does. server.test.js makes a self-signed pair
  with openssl, reads the API over https trusting it, finds plain http not
  answered, and a missing key refused; on the old code the extra arguments
  were ignored and nothing answered https. Not tried: a sae opening the
  team page over https from a self-signed or in-house CA.
- **P1 as decided** (2026-12-09): sae grew a page's `"memory <MB>"` line
  (sae's docs/app-capabilities.md, "Memory"; its spec_memory): a web page
  that asks for more than 32 MB runs with 32 until the person has answered,
  asked once in a bar under the address; Allow keeps the grant for the
  origin and loads the page again with the heap it asked for, Not now is
  kept too. The answers live in sae's storage root, outside every origin's
  folder. `app/sheet.ts` asks for 512 MB, what app.json gives the installed
  app (where the line changes nothing). spec_team's first step: Ann is
  asked, allows it, her page loads again with 512 MB; Bob says not now and
  goes on at 32 MB, as before. Without the line nobody is asked and the
  step fails.
- **P5 as decided: exports** (2026-12-09): `GET .../export?format=xlsx|csv`
  takes the workbook's text (now, or at `rev=`) and has the spreadsheet
  itself write it: the server starts a sae with no window on the app's
  pages it serves (`sae --app <app-dir> --control-stdio`,
  `AETHER_UI_HEADLESS=1`, a data folder of its own under `<data>/exports/`,
  `SHEET_SAE` names the sae, else the one beside the app), speaks sae's
  control channel to it (std.ipc frames on its stdin and stdout, as the
  CLI and the MCP server do), opens the text (`IMPORTTEXT`), picks the sheet
  (`SETACTIVESHEET`) and asks for the file (`SAVEXLSX`, or `EXPORTCSV`, what
  the cells show), then closes its input, which ends it. No second
  implementation: the xlsx is the app's own writer's. One export is one sae
  for about a second on the Mac (1.2 s for a CSV, 1.0 s for an xlsx, the
  sae's start most of it), in the request's own handler thread, outside the
  library actor. A failure answers 502 with the app's reason, and the
  export's folder (its sae's log) is kept. server.test.js: the CSV's
  formula worked out by the app (`Item,6,12`), the same at revision 1
  (`Item,5,10`), another sheet's values, an xlsx with both sheets, a bad
  format 400, an unknown sheet 502, not signed in 401; on the old code
  there was no such request. Not built: the page offering the download
  (sae's browser mode has no `documents` to save to; an export is a link a
  person or a script fetches with their token).

Found on the way:

- Aether: `std.http`'s `http_get_query_param` hands a value over as sent,
  still percent-encoded; the server decodes it with `std.url`.
- Aether: `string.string_pad_start(s, 8, "0")` type-checks (the pad is an
  `int` in the extern) and fails in the C compiler.
- macOS kills (SIGKILL) a new run of a binary rewritten in place while an
  older copy of it runs; the build scripts build aside and move it in.
