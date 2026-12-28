import { expect, test } from 'bun:test'
import { shiftSheet } from '../src/core/xlsx/structure'
import { MAX_ROWS, SheetData, T_NUM } from '../src/core/xlsx/workbook'

test('deleting a row from a sheet past Excel’s row limit keeps the remaining rows', () => {
  const total = MAX_ROWS + 11_425
  const d = new SheetData()
  d.maxRow = total - 1
  d.maxCol = 1
  d.rows = new Array(total)
  d.rows[4] = [0, T_NUM, 5, 0, 1, T_NUM, 1, 0]
  d.rows[5] = [0, T_NUM, 6, 0, 1, T_NUM, 1, 0]
  d.rows[total - 1] = [0, T_NUM, total, 0, 1, T_NUM, 1, 0]

  shiftSheet(d, 'over', 'row', 4, -1, [])

  expect(d.rows.length).toBe(total - 1)
  expect(d.maxRow).toBe(total - 2)
  expect(d.rows[4]?.[2]).toBe(6)
  expect(d.rows[total - 2]?.[2]).toBe(total)
})
