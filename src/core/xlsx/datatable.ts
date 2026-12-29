/**
 * What-if data tables (`<f t="dataTable">`). Their results are shown as the file has them: computing one means putting
 * each value of the edge into the input cell and computing the whole model again, which `calc.ts` has no way to do on
 * the side. So a table is one block in the guard (`whole.ts`), and an action that changes what it reads is told that
 * its results are not computed. Excel computes them when it opens the file.
 */
import { dataTables } from './cellxtra'
import { areasOf, shiftSqref } from './follow'
import type { Range } from './types'
import { colAt, MAX_COL, type SheetData } from './workbook'

/** the cells of an edge that are watched: a bound on what each action looks at */
const WATCHED = 20_000

const held = (d: SheetData, r: number, c: number): [number, unknown] | undefined => {
  const row = d.rows[r]
  const k = row ? colAt(row, c) : 0
  return row && row[k] === c ? [row[k + 1] as number, row[k + 2]] : undefined
}

export interface DataTable {
  /** the key of the cell that says it: its first */
  key: number
  range: Range
  /** the attributes of its `<f>`: one object for as long as the table is */
  dt: Record<string, string>
  /** the input cells */
  inputs: Range[]
}

/** the data tables of a sheet, where they are now. One whose first cell was given another value is none. */
export function* dataTablesOf(d: SheetData): Generator<DataTable> {
  for (const [key, x] of dataTables(d.xtra)) {
    const now = held(d, Math.floor(key / MAX_COL), key % MAX_COL)
    if (!x.dt || !now || now[0] !== x.t || now[1] !== x.v) continue
    const at = (ref: string | undefined) => {
      const moved = ref === undefined ? null : shiftSqref(ref, d.shifts)
      return moved === null ? undefined : areasOf(moved)?.[0]
    }
    const range = at(x.dt.ref)
    // (an input cell that was deleted leaves the table: its results are of what is read no more)
    const gone = (v: string | undefined) => v === '1' || v === 'true'
    const inputs = [gone(x.dt.del1) ? undefined : at(x.dt.r1), gone(x.dt.del2) ? undefined : at(x.dt.r2)].filter((i) => !!i)
    if (!range || range.r0 * MAX_COL + range.c0 !== key) continue
    yield { key, range, dt: x.dt, inputs }
  }
}

/** what a table's results are computed from, as far as the sheet shows it: its edges and input cells */
function read(d: SheetData, { range, inputs }: DataTable): string {
  const out: unknown[] = []
  const add = (r: number, c: number) => out.push(held(d, r, c)?.[1] ?? null)
  for (let c = Math.max(0, range.c0 - 1); c <= Math.min(range.c1, range.c0 + WATCHED); c++) if (range.r0) add(range.r0 - 1, c)
  if (range.c0) for (let r = range.r0; r <= Math.min(range.r1, range.r0 + WATCHED); r++) add(r, range.c0 - 1)
  for (const i of inputs) add(i.r0, i.c0)
  return JSON.stringify(out)
}

/** by table: what its results in the file belong to, and what was last found */
const seen = new WeakMap<object, { file: string; last: string }>()

/** notes what the tables of a sheet just read were computed from */
export function watchDataTables(d: SheetData): void {
  for (const t of dataTablesOf(d)) {
    const file = read(d, t)
    seen.set(t.dt, { file, last: file })
  }
}

/** the tables whose results are no more those of what they read, since this was last asked: by their first cell */
export function staleDataTables(d: SheetData): number[] {
  const out: number[] = []
  for (const t of dataTablesOf(d)) {
    const was = seen.get(t.dt)
    if (!was) continue
    const now = read(d, t)
    if (now !== was.last && now !== was.file) out.push(t.key)
    was.last = now
  }
  return out
}
