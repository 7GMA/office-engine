import { describe, expect, test } from 'bun:test'
import type { Table, TableCell, TableRow } from '../src/core/docx/types'
import { changedRows, joinRows } from '../src/react/docx/measure'

const cell = (rowSpan = 1): TableCell => ({ blocks: [], colSpan: 1, rowSpan, borders: {}, pad: [0, 0, 0, 0] }) as unknown as TableCell
const row = (...cells: TableCell[]): TableRow => ({ cells })
const table = (rows: TableRow[], cols = [100, 100]): Table => ({ t: 'tbl', cols, rows })
const plain = (n: number) => table(Array.from({ length: n }, () => row(cell(), cell())))
const edit = (t: Table, ...at: number[]): Table => ({ ...t, rows: t.rows.map((r, i) => (at.includes(i) ? { ...r, cells: [...r.cells] } : r)) })

describe('the rows of an edited table to measure again (#458)', () => {
  test('those that changed, however long the table', () => {
    const t = plain(1000)
    expect(changedRows(t, t)).toEqual([0, 0])
    expect(changedRows(t, { ...t })).toEqual([0, 0])
    expect(changedRows(t, edit(t, 0))).toEqual([0, 1])
    expect(changedRows(t, edit(t, 999))).toEqual([999, 1000])
    expect(changedRows(t, edit(t, 7, 9))).toEqual([7, 10])
  })

  test('with the rows a merged cell joins them to, as they are and as they were', () => {
    const t = plain(100)
    t.rows[10] = row(cell(3), cell())
    t.rows[11] = row(cell())
    t.rows[12] = row(cell(), cell())
    for (const r of [10, 11, 12]) expect(changedRows(t, edit(t, r))).toEqual([10, 13])
    expect(changedRows(t, edit(t, 13))).toEqual([13, 14])
    // the merge is taken apart: what it joined is still measured together
    const split = { ...t, rows: t.rows.map((r, i) => (i === 10 ? row(cell(), cell()) : r)) }
    expect(changedRows(t, split)).toEqual([10, 13])
  })

  test('all of it: other rows or columns, half of them changed, widths the first row gives', () => {
    const t = plain(100)
    expect(changedRows(t, { ...t, rows: t.rows.slice(1) })).toBeUndefined()
    expect(changedRows(t, { ...t, cols: [50, 150] })).toBeUndefined()
    expect(changedRows(t, edit(t, 0, 99))).toBeUndefined()
    const auto = table(plain(100).rows, [])
    expect(changedRows(auto, edit(auto, 50))).toBeUndefined()
    const wide = table(plain(100).rows, [100])
    expect(changedRows(wide, edit(wide, 50))).toBeUndefined()
  })

  test('the rows measured take their place among the others', () => {
    const old = { ys: [0, 10, 20, 30, 40, 50], head: 0, keep: [1, 4] }
    // row 2 is 25 high now; rendered with the rows before and after it
    const got = joinRows(old, 51, { lines: { ys: [1, 11, 36, 46], head: 0 }, height: 47 }, 2, 3)
    expect(got).toEqual({ l: { ys: [0, 10, 20, 45, 55, 65], head: 0, keep: [1, 4] }, h: 66 })
    // the last row: the border under it is measured with it
    expect(joinRows(old, 51, { lines: { ys: [1, 11, 31], head: 0 }, height: 33 }, 4, 5).h).toBe(62)
  })
})
