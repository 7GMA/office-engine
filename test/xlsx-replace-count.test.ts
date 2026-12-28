/** *Replace all* says how many cells it changed, and how many it left as they are (#851) */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

type Cells = Parameters<typeof rows>[0]
const open = async (cells: Cells, tail = '', hide = 0) => {
  const xml = rows(cells)
  return openBook(await book({ sheets: [{ name: 'S', rows: hide ? xml.replace(`<row r="${hide}">`, `<row r="${hide}" hidden="1">`) : xml, tail }] }))
}
const replace = async (o: Awaited<ReturnType<typeof open>>, q: string, by: string, opts = {}, at?: { r: number; c: number }) =>
  ((await o.engine.call('xlsx.replace', [0, q, by, opts, at])) as { replaced?: { cells: number; left: number } } | null)?.replaced

test('cells changed, not places in them; one of a cell alone says nothing', async () => {
  const o = await open([...Array.from({ length: 39 }, (_, i) => [`cat ${i + 1}`]), ['cat and cat']])
  expect(await replace(o, 'cat', 'ox', {}, { r: 0, c: 0 })).toBeUndefined()
  expect(await replace(o, 'cat', 'ox')).toEqual({ cells: 39, left: 0 })
  expect(await replace(o, 'cat', 'ox')).toBeUndefined()
  expect(await o.shown(0, 39, 0)).toBe('ox and ox')
})

test('left as they are: results of formulas, rows the filter hides; not those that say it already', async () => {
  const o = await open([['Pet', 'Copy'], ['cat', { f: 'A2', v: 'cat' }], ['Cat', { f: 'A3', v: 'Cat' }], ['CAT', 'dog']], '<autoFilter ref="A1:B4"><filterColumn colId="1"><filters><filter val="cat"/></filters></filterColumn></autoFilter>', 4)
  expect(await replace(o, 'cat', 'cat')).toEqual({ cells: 1, left: 3 })
  expect(await o.shown(0, 2, 0)).toBe('cat')
  // in formulas: what they show is not looked at
  expect(await replace(o, 'A2', 'A3', { formulas: true })).toEqual({ cells: 1, left: 0 })
})
