/**
 * Which cells of a selection a command works on, where the sheet's filter hides rows: it works on the rows shown and
 * leaves the others as they are. A row hidden within the filter's range counts as hidden by it, also one hidden by hand;
 * elsewhere rows hidden by hand are worked on like any other (a sort apart). The one rule for the editor and the view.
 */
import type { Merge, Range } from './types'
import { MAX_ROWS } from './workbook'

/** rows as runs [first, last], in order and apart */
export type RowRuns = [number, number][]

/** whether the filter over `filter` has row `r` hidden; `hidden`: the row is */
export const filteredRow = (filter: Merge | null | undefined, r: number, hidden: boolean): boolean => !!filter && hidden && r > filter.r0 && r <= filter.r1

/** the runs of the rows given (in any order) */
export function runsOf(rows: number[]): RowRuns {
  const out: RowRuns = []
  for (const r of rows.sort((a, b) => a - b)) {
    const last = out[out.length - 1]
    if (last && last[1] === r - 1) last[1] = r
    else out.push([r, r])
  }
  return out
}

/** whether `x` is runs of rows of a sheet (one from a peer or a host is checked before it is used: rows past a sheet's last would be walked one by one) */
export function isRuns(x: unknown): x is RowRuns {
  let at = -1
  return Array.isArray(x) && x.every((r) => Array.isArray(r) && r.length === 2 && Number.isInteger(r[0]) && Number.isInteger(r[1]) && r[0] > at && r[1] >= r[0] && r[1] < MAX_ROWS && ((at = r[1]), true))
}

export function inRuns(runs: RowRuns, r: number): boolean {
  let lo = 0
  let hi = runs.length - 1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (runs[mid][1] < r) lo = mid + 1
    else if (runs[mid][0] > r) hi = mid - 1
    else return true
  }
  return false
}

/** `range` less the rows of `skip`: the blocks of rows left, top to bottom */
export function rowsLeft(range: Range, skip: RowRuns): Range[] {
  const out: Range[] = []
  let from = range.r0
  for (const [a, b] of skip) {
    if (b < from || a > range.r1) continue
    if (a > from) out.push({ ...range, r0: from, r1: a - 1 })
    from = b + 1
  }
  if (from <= range.r1) out.push({ ...range, r0: from })
  return out
}

/** the first `n` rows from `from` on that are not in `skip`: where the rows of a block pasted there go */
export function rowsFrom(from: number, n: number, skip: RowRuns): number[] {
  const out: number[] = []
  for (let r = from, k = 0; out.length < n; r++) {
    while (k < skip.length && skip[k][1] < r) k++
    if (k < skip.length && skip[k][0] <= r) r = skip[k][1]
    else out.push(r)
  }
  return out
}
