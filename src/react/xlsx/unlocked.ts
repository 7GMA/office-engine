/** Tab in a protected sheet: from one cell that can be typed in to the next, as a form is filled in. */
import type { Merge, UnlockedRows } from '../../core/xlsx/types'
import type { Axis } from './axis'

/** the index of the first run of rows that ends at row `r` or after */
function runAt(list: readonly UnlockedRows[], r: number): number {
  let lo = 0
  let hi = list.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (list[mid].r1 < r) lo = mid + 1
    else hi = mid
  }
  return lo
}

export function isUnlocked(list: readonly UnlockedRows[], r: number, c: number): boolean {
  const run = list[runAt(list, r)]
  return !!run && run.r0 <= r && run.cols.some(([a, b]) => a <= c && c <= b)
}

export interface Form {
  unlocked?: UnlockedRows[]
  merges: readonly Merge[]
  rowAxis: Pick<Axis, 'size' | 'count'>
  colAxis: Pick<Axis, 'size' | 'count'>
  /** the rows and columns that have cells */
  rows: number
  cols: number
}

/**
 * The unlocked cell after `at` (`back`: before it), along the rows, the first one after the last. Hidden cells and those
 * under a merged one are passed over. Undefined: the sheet is not protected, or no other cell is unlocked.
 */
export function nextUnlocked(s: Form, at: { r: number; c: number }, back: boolean): { r: number; c: number } | undefined {
  const list = s.unlocked
  if (!list?.length) return undefined
  // (going back starts from the last cell there is, not from the end of the sheet: a whole column may be unlocked)
  const lastR = back ? Math.max(s.rows - 1, at.r) : s.rowAxis.count - 1
  const lastC = back ? Math.max(s.cols - 1, at.c) : s.colAxis.count - 1
  /** the first cell of row `r` that will do, after `from` (before it, going back) */
  const inRow = (r: number, cols: UnlockedRows['cols'], from: number): number | undefined => {
    if (!s.rowAxis.size(r)) return undefined
    const covers = s.merges.filter((m) => m.r0 <= r && r <= m.r1)
    const fits = (c: number) => s.colAxis.size(c) > 0 && !covers.some((m) => m.c0 <= c && c <= m.c1 && (m.r0 !== r || m.c0 !== c))
    if (!back) {
      for (const [a, b] of cols) for (let c = Math.max(a, from + 1); c <= Math.min(b, lastC); c++) if (fits(c)) return c
    } else for (let i = cols.length - 1; i >= 0; i--) for (let c = Math.min(cols[i][1], from - 1, lastC); c >= cols[i][0]; c--) if (fits(c)) return c
    return undefined
  }
  const start = Math.min(runAt(list, at.r), back ? list.length - 1 : list.length)
  // the runs once around: the one `at` is in comes first and last
  for (let n = 0; n <= list.length; n++) {
    const i = back ? start - n : start + n
    const run = list[((i % list.length) + list.length) % list.length]
    const around = back ? i < 0 : i >= list.length
    const step = back ? -1 : 1
    // (rows of the first pass: from the one of `at` on; of the second: up to it)
    let r = back ? Math.min(run.r1, around ? lastR : at.r) : Math.max(run.r0, around ? 0 : at.r)
    const end = back ? Math.max(run.r0, around ? at.r : 0) : Math.min(run.r1, around ? at.r : lastR)
    for (; back ? r >= end : r <= end; r += step) {
      const c = inRow(r, run.cols, r === at.r && !around ? at.c : back ? Infinity : -1)
      if (c === undefined) continue
      return r === at.r && c === at.c ? undefined : { r, c }
    }
  }
  return undefined
}
