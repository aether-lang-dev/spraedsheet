// A structural edit as data: rows or columns inserted, deleted or swapped, a
// block of cells moved (a cut and paste), or a rectangle's rows put in another
// order (a sort). A command that moves cells about says so (Workbook.onMove),
// a team workbook keeps what its op moved beside its lines (team.ts), and the
// history of a cell follows it back through them. Where a cell goes is what
// shift.ts's edits (and, for an order, sortfind.ts's) make of it.
import type { Addr } from "./address.ts";
import { blockMoved, deleted, inserted, swapped } from "./shift.ts";
import type { Edit, Scope } from "./shift.ts";
import { rearrangedMoves } from "./sortfind.ts";

export type Axis = "row" | "col";
export type Move =
  | { readonly insert: number; readonly n: number; readonly axis: Axis }
  | { readonly delete: number; readonly n: number; readonly axis: Axis }
  | { readonly swap: readonly [number, number]; readonly axis: Axis }
  | { readonly block: readonly [Addr, Addr]; readonly by: { readonly cols: number; readonly rows: number } }
  // The rectangle's rows: the one each place, from its top down, takes its cells from.
  | { readonly order: readonly number[]; readonly range: readonly [Addr, Addr] };

// The edit a move is, for rewriting references (all but an order, whose rows
// are rewritten as copies, sortfind.ts).
export function editOf(m: Move, moves?: Scope): Edit {
  if ("insert" in m) return inserted(m.axis, m.insert, m.n, moves);
  if ("delete" in m) return deleted(m.axis, m.delete, m.n, moves);
  if ("swap" in m) return swapped(m.axis, m.swap[0], m.swap[1], moves);
  if ("block" in m) return blockMoved(m.block, m.by, moves);
  throw new RangeError("an order of rows is not an edit of references");
}

const STILL = { col: false, row: false };

// Where a cell of the sheet goes: null when the move deletes it, or (an
// insert) pushes it off the sheet.
export function whereTo(m: Move): (a: Addr) => Addr | null {
  if ("order" in m) return rearrangedMoves(m.range[0], m.range[1], m.order);
  const e = editOf(m);
  return (a) => e.cell(a, STILL);
}

// The move that takes it back: where a cell after `m` was before it (null
// for a cell `m` made: an inserted row or column, a place a moved block
// emptied is still the place it was).
export function undone(m: Move): Move {
  if ("insert" in m) return { delete: m.insert, n: m.n, axis: m.axis };
  if ("delete" in m) return { insert: m.delete, n: m.n, axis: m.axis };
  if ("swap" in m) return m;
  if ("block" in m) {
    const [a, b] = m.block, by = m.by;
    return { block: [{ col: a.col + by.cols, row: a.row + by.rows }, { col: b.col + by.cols, row: b.row + by.rows }], by: { cols: -by.cols, rows: -by.rows } };
  }
  const top = Math.min(m.range[0].row, m.range[1].row), back: number[] = [];
  m.order.forEach((from, i) => { back[from - top] = top + i; });
  return { order: back, range: m.range };
}
