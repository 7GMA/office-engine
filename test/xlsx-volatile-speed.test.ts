/**
 * Formulas computed at every change (OFFSET, INDIRECT) are listed among the readers under what they ask for, so finding
 * who reads the cells a spill fills costs what finding the readers of a reference does: an edit grows with the size of
 * the workbook, not with its square.
 */
import { describe, expect, test } from 'bun:test'
import { colName } from '../src/core/xlsx/formula'
import { book, openBook } from './xlsx-builder'

type Cell = { r: number; c: number; input: string }

/** the least of a few edits of Z1 in a workbook of these formulas, and what `ref` then shows */
async function edit(cells: Cell[], ref: { r: number; c: number }) {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="Z1"><v>1</v></c></row>' }] }))
  await o.engine.call('xlsx.set', [0, cells])
  let best = Infinity
  for (let i = 0; i < 7; i++) {
    const t = performance.now()
    await o.set(0, 'Z1', String(i + 2))
    best = Math.min(best, performance.now() - t)
  }
  return { best, shown: await o.shown(0, ref.r, ref.c) }
}

/** OFFSET formulas that each read the cell above, none reading the spill beside them */
const apart = async (n: number) => {
  const cells: Cell[] = [{ r: 0, c: 0, input: `=SEQUENCE(${n},1,$Z$1)` }]
  for (let i = 0; i < n; i++) cells.push({ r: i, c: 2, input: i ? `=OFFSET(C${i + 1},-1,0)+$Z$1` : '=$Z$1' })
  const out = await edit(cells, { r: n - 1, c: 2 })
  expect(out.shown).toBe(String(8 * n))
  return out.best
}

/** a chain of OFFSET that starts at a cell a spill fills */
const hanging = async (n: number) => {
  const cells: Cell[] = [{ r: 0, c: 0, input: '=SEQUENCE(2,1,$Z$1)' }]
  for (let i = 0; i < n; i++) cells.push({ r: i, c: 2, input: i ? `=OFFSET(C${i},0,0)+1` : '=OFFSET(A1,1,0)' })
  const out = await edit(cells, { r: n - 1, c: 2 })
  expect(out.shown).toBe(String(9 + n - 1))
  return out.best
}

/** dynamic array formulas in a row, each reading the one before by INDIRECT */
const inARow = async (n: number) => {
  const cells: Cell[] = [{ r: 0, c: 0, input: '=SEQUENCE(2,1,$Z$1)' }]
  for (let i = 0; i < n; i++) cells.push({ r: 0, c: 2 + i * 2, input: `=INDIRECT("${i ? `${colName(i * 2)}1` : 'A2'}")+SEQUENCE(2,1,1,0)` })
  const out = await edit(cells, { r: 0, c: 2 + (n - 1) * 2 })
  expect(out.shown).toBe(String(9 + n))
  return out.best
}

describe('the cost of an edit beside formulas computed at every change', () => {
  for (const [name, time, n] of [
    ['a long spill and many OFFSET', apart, 6000],
    ['a chain of OFFSET on a spill', hanging, 4000],
    ['a row of spills each reading the one before by INDIRECT', inARow, 400],
  ] as const) {
    test(`${name}: twice the size, about twice the time`, async () => {
      await time(n)
      const small = await time(n)
      // (compared pair by pair it would be four times the work, and more; what a busy machine adds is not the size's)
      expect(await time(2 * n)).toBeLessThan(3 * small + 60)
    }, 60_000)
  }
})
