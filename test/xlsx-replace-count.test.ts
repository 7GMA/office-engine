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
  const o = await open([['Pet', 'Copy'], ['cat', { f: '"cat"', v: 'cat' }], ['Cat', { f: '"Cat"', v: 'Cat' }], ['CAT', 'dog']], '<autoFilter ref="A1:B4"><filterColumn colId="1"><filters><filter val="cat"/></filters></filterColumn></autoFilter>', 4)
  expect(await replace(o, 'cat', 'cat')).toEqual({ cells: 1, left: 3 })
  expect(await o.shown(0, 2, 0)).toBe('cat')
  // in formulas: what they show is not looked at
  expect(await replace(o, '"Cat"', '"cow"', { formulas: true, matchCase: true })).toEqual({ cells: 1, left: 0 })
})

test('a formula that follows is not left, also where the new text holds the old one (review of #927)', async () => {
  const o = await open([['cat', { f: 'A1', v: 'cat' }], ['x', { f: '"cat"', v: 'cat' }]])
  expect(await replace(o, 'cat', 'cats')).toEqual({ cells: 1, left: 1 })
  expect([await o.shown(0, 0, 0), await o.shown(0, 0, 1)]).toEqual(['cats', 'cats'])
  // in formulas: what they say is compared, not what they show
  const f = await open([[1, { f: 'A1*2', v: 2 }], [3, { f: 'A1+A1', v: 2 }]])
  expect(await replace(f, 'A1', 'A12', { formulas: true })).toEqual({ cells: 2, left: 0 })
})

test('a number that reads the same after it is typed over is left (review of #927)', async () => {
  const o = await open([[1], [21]])
  expect(await replace(o, '1', '01')).toEqual({ cells: 1, left: 1 })
  expect([await o.shown(0, 0, 0), await o.shown(0, 1, 0)]).toEqual(['1', '201'])
})

test('a formula that shows the new text with the cell it reads is not left; one that joins letters is', async () => {
  const o = await open([['cat', { f: 'A1&" 1"', v: 'cat 1' }], ['ca', { f: 'A2&"t"', v: 'cat' }]])
  expect(await replace(o, 'cat', 'ox')).toEqual({ cells: 1, left: 1 })
  expect([await o.shown(0, 0, 1), await o.shown(0, 1, 1)]).toEqual(['ox 1', 'cat'])
})
