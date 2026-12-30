/** what follows cells when they move, as in Excel: range ends, names, tables, calculated columns, sorts, validations */
import { describe, expect, test } from 'bun:test'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { moveRefsInFormula, type MoveOp } from '../src/core/xlsx/formula'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'

const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
/** what the view sends for a cut of `src` of sheet `from` pasted with its top left at `to` of `sheet` */
async function cutPaste(o: Opened, src: string, to: string, from = 0, sheet = from) {
  const clip = (await o.engine.call('xlsx.copy', [from, range(src), true])) as XlsxClip
  const [d, g] = [range(to), clip.range]
  const op: SheetOp = { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
  return (await o.engine.call('xlsx.sheetOp', [sheet, op])) as any
}
const shown = (o: Opened, sheet: number, ...refs: string[]) => Promise.all(refs.map((x) => o.shown(sheet, at(x).r, at(x).c)))
const formulas = (o: Opened, sheet: number, ...refs: string[]) => Promise.all(refs.map((x) => o.formula(sheet, at(x).r, at(x).c)))
const open = async (spec: BookSpec) => openBook(await book(spec))
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])

describe('a block that holds one end of a range takes it along (#1224)', () => {
  const moved = (text: string, src: string, to: string, sheets = ['S', 'S']) => {
    const g = range(src)
    const d = at(to)
    const op: MoveOp = { from: sheets[0], to: sheets[1], ...g, dr: d.r - g.r0, dc: d.c - g.c0 }
    return moveRefsInFormula(text, op, 'S', 'S', true)
  }

  test('the last rows and the first ones, further out in the same columns', () => {
    expect(moved('SUM(B2:B7)+SUM($B$2:$B$7)', 'A6:B7', 'A8')).toBe('SUM(B2:B9)+SUM($B$2:$B$9)')
    expect(moved('SUM(B5:B9)', 'B5:B6', 'B2')).toBe('SUM(B2:B9)')
    expect(moved('SUM(A2:C2)', 'C1:C3', 'E1')).toBe('SUM(A2:E2)')
    expect(moved('SUM(C2:E2)', 'C2', 'A2')).toBe('SUM(A2:E2)')
    // whole columns, and whole rows
    expect(moved('SUM(B:D)', 'D1:D1048576', 'F1')).toBe('SUM(B:F)')
    expect(moved('SUM(B:B)', 'B1:B1048576', 'D1')).toBe('SUM(D:D)')
    expect(moved('SUM(2:4)', 'A4:XFD4', 'A6')).toBe('SUM(2:6)')
  })

  test('a part of the end, inwards, to the side, past the start, to another sheet, a 3-D reference: as it was', () => {
    for (const [f, src, to] of [
      ['SUM(A2:C7)', 'A6:B7', 'A8'], // a range of more columns than the block
      ['SUM(B2:B7)', 'B7', 'B5'], // inwards
      ['SUM(B2:B7)', 'B7', 'C8'], // to the side
      ['SUM(B2:B7)', 'B7', 'B1'], // past the start
      ['SUM(B2:B7)', 'B4', 'B9'], // a middle cell
      ['SUM(B:B)', 'B1:B50', 'D1'], // not the whole column
      ['SUM(S:T!B2:B7)', 'B7', 'B9'],
    ]) expect(moved(f, src, to)).toBe(f)
    expect(moved('SUM(B2:B7)', 'B7', 'B9', ['S', 'T'])).toBe('SUM(B2:B7)')
  })

  test('formulas and a name: the totals stay, Undo and Redo, and the saved file', async () => {
    const grid = [['', 'Amount'], ['Rent', 9000], ['Food', 4000], ['Car', 1500], ['Gas', 500], ['Cleaning', 1500], ['Net', 1000]]
    const o = await open({
      names: '<definedName name="Amounts">S!$B$2:$B$7</definedName>',
      sheets: [{ name: 'S', rows: rows(grid) + rows([[{ f: 'SUM(B2:B7)' }, { f: 'COUNT(B2:B7)' }, { f: 'VLOOKUP("Cleaning",A2:B7,2,FALSE)' }, { f: 'SUM(Amounts)' }]], 20) }],
    })
    const cells = ['A21', 'B21', 'C21', 'D21']
    expect(await shown(o, 0, ...cells)).toEqual(['17500', '6', '1500', '17500'])
    await cutPaste(o, 'A6:B7', 'A8')
    expect(await shown(o, 0, ...cells)).toEqual(['17500', '6', '1500', '17500'])
    expect(await formulas(o, 0, 'A21')).toEqual(['=SUM(B2:B9)'])
    await undo(o)
    expect(await formulas(o, 0, 'A21')).toEqual(['=SUM(B2:B7)'])
    await redo(o)
    expect(await formulas(o, 0, 'A21')).toEqual(['=SUM(B2:B9)'])
    const zip = await o.save()
    expect(await zip.text('xl/workbook.xml')).toContain('S!$B$2:$B$9')
    const re = await openBook(zip.blob)
    expect(await shown(re, 0, ...cells)).toEqual(['17500', '6', '1500', '17500'])
  })
})
