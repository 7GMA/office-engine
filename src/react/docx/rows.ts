/** Tracked changes of the rows and cells of a table: a row put in or deleted, a cell of a column that was. */
import { goesWith } from '../../core/docx/spec'
import type { Block, Paragraph, Table, TableCell, TableRow, TrackMark } from '../../core/docx/types'
import { deleteRow, gridOf, scaleCols, type NewPara } from './tables'
import { changeSpans, resolveRuns } from './track'

/** the tracked changes of row `r` itself and of its cells (a column that was put in is one in each of them) */
export const rowChanges = (r: TableRow): TrackMark[] => [r, ...r.cells].flatMap((x) => (x.tc ? [x.tc] : []))
/** the rows of `t` with such changes */
export const changedRows = (t: Table): number[] => t.rows.flatMap((r, ri) => (rowChanges(r).length ? [ri] : []))

const like = (a: TrackMark, b: TrackMark) => a.k === b.k && a.author === b.author

/** `p` with those of its changes decided that are what `tc`, its row's, is */
function decidedWith(p: Paragraph, tc: TrackMark, accept: boolean): Paragraph {
  const spans = changeSpans(p).filter((x) => !x.brk && like(x.tc, tc))
  if (!spans.length) return p
  let { runs, end } = p
  for (const x of spans.reverse()) {
    if (x.mark) end = undefined
    else runs = resolveRuns(runs, x.a, x.b, accept)
  }
  return { ...p, runs, end, edited: true }
}

/** in place of the change of a row or cell that goes: the commands that take it out copy it */
export const GOES: TrackMark = { k: 'del' }

/**
 * `t` without its rows and cells that are marked `GOES`; null when no row is left. `back`: they were put in, so that a row
 * with no other cell of its own, but under merged ones, was there before them.
 */
export function without(t: Table, back: boolean, mk: NewPara): Table | null {
  if (t.rows.every((r) => r.tc === GOES)) return null
  let out: Table | null = t
  for (let ri = t.rows.length - 1; ri >= 0 && out; ri--) if (out.rows[ri].tc === GOES) out = deleteRow(out, ri, mk)
  if (!out || !out.rows.some((r) => r.cells.some((c) => c.tc === GOES))) return out
  const { cells, nCols } = gridOf(out)
  // (a column that goes takes its width along; cells of some rows alone leave those shorter)
  const col = Array.from({ length: nCols }, () => [0, 0])
  for (const { g, cell } of cells) for (let k = g; k < g + cell.colSpan; k++) col[k][cell.tc === GOES ? 0 : 1]++
  const goes = col.map(([gone, stay]) => gone > 0 && !stay)
  const under = new Set(cells.flatMap(({ ri, cell }) => (cell.tc === GOES ? [] : Array.from({ length: cell.rowSpan - 1 }, (_, k) => ri + k + 1))))
  const rows = out.rows.map((r, ri): TableRow => {
    const left = r.cells.filter((c) => c.tc !== GOES)
    const before = r.before && r.before - goes.slice(0, r.before).filter(Boolean).length
    return { ...r, ...(r.before === undefined ? {} : { before }), cells: left, ...(left.length || (under.has(ri) && (back || (!r.cells.length && !goes.includes(true)))) ? {} : { tc: GOES }) }
  })
  const total = out.cols.reduce((a, b) => a + b, 0)
  const cols = out.cols.filter((_, g) => !goes[g])
  return cols.length ? without({ ...out, rows, cols: total ? scaleCols(cols, total) : cols }, back, mk) : null
}

/**
 * `t` with the changes of `rows` and of their cells accepted or rejected; null when no row is left. `inside`: what was
 * done to a row that stays was done to what is in it too: its text put in, or deleted, with it is decided with it.
 */
export function resolveRows(t: Table, rows: ReadonlySet<number>, accept: boolean, mk: NewPara, inside = false): Table | null {
  const decided = (tc: TrackMark) => (goesWith(tc, accept) ? GOES : null)
  const marked = t.rows.map((r, ri): TableRow => {
    if (!rows.has(ri) || !rowChanges(r).length) return r
    const { tc } = r
    const cells = r.cells.map((c): TableCell => {
      const blocks = inside && tc && !goesWith(tc, accept) ? c.blocks.map((b) => (b.t === 'p' ? decidedWith(b, tc, accept) : b)) : c.blocks
      return { ...c, blocks, ...(c.tc ? { tc: decided(c.tc) } : {}) }
    })
    return { ...r, cells, ...(tc ? { tc: decided(tc) } : {}) }
  })
  return without({ ...t, rows: marked }, !accept, mk)
}

/** `blocks` without the rows and cells that are deleted as a tracked change, and the tables with nothing else */
export const live = (blocks: Block[]): Block[] =>
  blocks.flatMap((b): Block[] => {
    if (b.t !== 'tbl') return [b]
    const rows = changedRows(b)
    const t = rows.length ? resolveRows(b, new Set(rows), true, () => ({ t: 'p', ps: {}, runs: [] })) : b
    return t ? [t] : []
  })

/**
 * Table `t` with the tables in its cells, and the paragraphs it does not edit, as `now` has them: the same table of the
 * file, read again after its XML changed. `look`: the look of its rows and cells too, while it is as the file has it.
 */
export function withNested(t: Table, now: Table, look = false): Table {
  const cell = (c: TableCell | undefined, own: TableCell | undefined): TableCell => {
    if (!c) return own!
    const blocks = c.blocks.map((b) => {
      if (b.t !== 'tbl' || !b.nest) return b
      const [ri, ci, k] = b.nest
      const x = now.rows[ri]?.cells.find((o) => o.src?.[1] === ci)?.blocks.find((n) => n.t === 'tbl' && n.nest?.[2] === k)
      return x ?? b
    })
    return own ? { ...own, blocks, tc: c.tc } : { ...c, blocks }
  }
  const asRead = look && t.tid === undefined && t.rows.length === now.rows.length
  const rows = t.rows.map((r, ri): TableRow => {
    const own = asRead ? now.rows[ri] : undefined
    return { ...(own ?? r), tc: r.tc, cells: own ? own.cells.map((o) => cell(r.cells.find((c) => c.src?.[1] === o.src?.[1]), o)) : r.cells.map((c) => cell(c, undefined)) }
  })
  return asRead ? { ...now, rows } : { ...t, rows }
}
