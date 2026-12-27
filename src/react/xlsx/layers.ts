/**
 * What the grid draws across cells rather than in one cell's box, in the order the printed page does (`draw.ts`):
 * fills, gridlines (not under text that runs over them), text, borders (one line for the edge two cells share).
 */
import { edgeBorder, type BorderLine, type Side } from '../../core/xlsx/borders'
import { stopsOf } from '../../core/xlsx/textrun'
import type { CellOut } from '../../core/xlsx/types'

/** a row's cells in column order, by column, and the columns of those that stop text */
export interface RowIndex {
  cells: CellOut[]
  at: Map<number, CellOut>
  stops: number[]
}

/** (found once for a row as read: looking past the view for text that runs into it must not walk the row at every frame) */
const indexes = new WeakMap<CellOut[], RowIndex>()

export function rowIndex(row: CellOut[]): RowIndex {
  let x = indexes.get(row)
  if (!x) {
    // (a file may give a row's cells out of order)
    const cells = row.every((c, i) => !i || row[i - 1][0] <= c[0]) ? row : [...row].sort((a, b) => a[0] - b[0])
    indexes.set(row, (x = { cells, at: new Map(cells.map((c) => [c[0], c])), stops: stopsOf(cells) }))
  }
  return x
}

/**
 * The rows (columns) a pane takes text and borders from. Across a freeze line the cells are next to each other only
 * while the other pane is not scrolled along that axis: once it is, each pane ends at the line. `frozen`: how many are
 * frozen, `scrolled`: how far the others are, `inFrozen`: whether this pane is the frozen one.
 */
export function paneSide(frozen: number, scrolled: number, inFrozen: boolean): [number, number] {
  if (!frozen || scrolled <= 0) return [0, Infinity]
  return inFrozen ? [0, frozen - 1] : [frozen, Infinity]
}

/** a piece of a line: along x (`across`) or y, from `from` to `to`, `at` on the other axis */
export interface Line {
  /** its edge and its place along it: the same line as the sheet scrolls */
  key: string
  across: boolean
  at: number
  from: number
  to: number
  css: string
}

/**
 * The borders along the edges of the rows and columns shown, in sheet px. `rows` and `cols` list the shown indices with
 * the one before the first (-1 at the start of the sheet) and the one after the last, whose borders are on the same
 * edges. A line lies on its gridline, but not before the pane's first px (`ox`, `oy`) when its edge is in the pane: there
 * it would be cut off. The pieces that meet end to end and look alike are one.
 */
export function borderLines(rows: number[], cols: number[], rowPos: (r: number) => number, colPos: (c: number) => number, given: (r: number, c: number, side: Side, next: number) => BorderLine | undefined, ox: number, oy: number): Line[] {
  const out: Line[] = []
  // (a line of `w` px about the last px before the edge, as the gridline lies)
  const start = (edge: number, w: number, first: number) => Math.max(Math.min(edge, first), edge - 1 - Math.floor((w - 1) / 2))
  const along = (across: boolean, list: number[], other: number[]) => {
    const pos = across ? rowPos : colPos
    const otherPos = across ? colPos : rowPos
    const first = across ? oy : ox
    const otherFirst = across ? ox : oy
    for (let i = 0; i + 1 < list.length; i++) {
      const a = list[i]
      const b = list[i + 1]
      let run: Line | undefined
      let n = 0
      for (let k = 1; k + 1 < other.length; k++) {
        const x = other[k]
        const line = across
          ? edgeBorder(given(a, x, 'borderBottom', b), given(b, x, 'borderTop', a))
          : edgeBorder(given(x, a, 'borderRight', b), given(x, b, 'borderLeft', a))
        if (!line) continue
        const css = `${line.w}px ${line.style} ${line.color}`
        const from = start(otherPos(x), line.w, otherFirst)
        const to = start(otherPos(x + 1), line.w, otherFirst) + line.w
        const at = start(pos(b), line.w, first)
        if (run && run.css === css && from <= run.to) run.to = to
        else out.push((run = { key: `b${across ? 'h' : 'v'}${b}:${n++}`, across, at, from, to, css }))
      }
    }
  }
  along(true, rows, cols)
  along(false, cols, rows)
  return out
}
