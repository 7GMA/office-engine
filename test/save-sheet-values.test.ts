/** A sheet that is written after an edit says what is shown: the values of its formulas, and the cells it uses. */
import { restore, shiftSheet, snapshot } from '../src/core/xlsx/structure'
import { MAX_COL, SheetData } from '../src/core/xlsx/workbook'
import { describe, expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

const SHEET = 'xl/worksheets/sheet1.xml'
const cellOf = (xml: string, ref: string) => new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(xml)?.[0]
const dimension = (xml: string) => /<dimension ref="([^"]*)"\/>/.exec(xml)?.[1]

describe('formulas the file gives no value for (#729)', () => {
  const source = () =>
    book({
      sheets: [
        {
          name: 'S',
          rows:
            rows([[10, { f: 'A1*2' }], [20, { f: 'A2*2' }], [30, { f: 'A3*2' }]]) +
            '<row r="5"><c r="B5"><f>SUM(B1:B3)</f><v></v></c><c r="C5"><f>NOSUCHFUNCTION(1)</f></c><c r="D5" t="str"><f>"=x"</f></c><c r="E5"><f>IFERROR(C5,0)</f></c><c r="F5"><f>E5+1</f></c></row>',
        },
      ],
    })
  const computed = async (o: Awaited<ReturnType<typeof openBook>>) => {
    for (let i = 0; i < 200 && (await o.shown(0, 4, 1)) !== '120'; i++) await new Promise((r) => setTimeout(r, 5))
  }

  test('are saved with the value shown once the sheet is written; an unsupported one, and what reads it, stay as it was', async () => {
    const o = await openBook(await source())
    await computed(o)
    await o.set(0, 'A1', '11')
    const xml = await (await o.save()).text(SHEET)
    expect(cellOf(xml, 'B1')).toBe('<c r="B1"><f>A1*2</f><v>22</v></c>')
    expect(cellOf(xml, 'B2')).toBe('<c r="B2"><f>A2*2</f><v>40</v></c>')
    expect(cellOf(xml, 'B3')).toBe('<c r="B3"><f>A3*2</f><v>60</v></c>')
    expect(cellOf(xml, 'B5')).toBe('<c r="B5"><f>SUM(B1:B3)</f><v>122</v></c>')
    expect(cellOf(xml, 'C5')).toBe('<c r="C5"><f>NOSUCHFUNCTION(1)</f></c>')
    expect(cellOf(xml, 'E5')).toBe('<c r="E5"><f>IFERROR(C5,0)</f></c>')
    expect(cellOf(xml, 'F5')).toBe('<c r="F5"><f>E5+1</f></c>')
    expect(cellOf(xml, 'D5')).toBe('<c r="D5" t="str"><f>"=x"</f><v>=x</v></c>')
  })

  test('are left without one in a file nobody edited', async () => {
    const o = await openBook(await source())
    await computed(o)
    const xml = await (await o.save()).text(SHEET)
    expect(cellOf(xml, 'B2')).toBe('<c r="B2"><f>A2*2</f></c>')
  })
})

describe('<dimension> names the cells the saved sheet holds (#730)', () => {
  const source = (head = '<dimension ref="A1:B3"/>') => book({ sheets: [{ name: 'S', head, rows: rows([[1, 2], [3, 4], [5, 6]]) }] })
  const saved = async (edit: (o: Awaited<ReturnType<typeof openBook>>) => Promise<unknown>, head?: string) => {
    const o = await openBook(await source(head))
    await edit(o)
    return dimension(await (await o.save()).text(SHEET))
  }

  test('a cell typed outside the range', async () => expect(await saved((o) => o.set(0, 'D9', 'new'))).toBe('A1:D9'))
  test('cells cleared', async () =>
    expect(
      await saved(async (o) => {
        for (const ref of ['A3', 'B3', 'B1', 'B2']) await o.set(0, ref, '')
      }),
    ).toBe('A1:A2'))
  test('every cell cleared', async () =>
    expect(
      await saved(async (o) => {
        for (const ref of ['A1', 'B1', 'A2', 'B2', 'A3', 'B3']) await o.set(0, ref, '')
      }),
    ).toBe('A1'))
  test('a row inserted above', async () => expect(await saved((o) => o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }]))).toBe('A3:B5'))
  test('written with an end tag', async () => expect(await saved((o) => o.set(0, 'C1', '1'), '<dimension ref="A1:B3"></dimension>')).toBe('A1:C3'))
  test('empty cells the file keeps are in it', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', head: '<dimension ref="A1:F8"/>', rows: rows([[1, 2]]) + '<row r="8"><c r="F8" t="n"/></row>' }] }))
    await o.set(0, 'B1', '7')
    const xml = await (await o.save()).text(SHEET)
    expect(xml).toContain('r="F8"')
    expect(dimension(xml)).toBe('A1:F8')
  })
  test('a sheet that says none gets none', async () => expect(await saved((o) => o.set(0, 'D9', '1'), '')).toBeUndefined())
  test('a new workbook', async () => {
    const o = await openBook(await source('<dimension ref="A1"/>'))
    await o.set(0, 'C7', 'x')
    expect(dimension(await (await o.save()).text(SHEET))).toBe('A1:C7')
  })
})

describe('the rules of the extension list are rules of the sheet (#734)', () => {
  const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
  const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
  const ext =
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations count="1" xmlns:xm="${XM}">` +
    '<x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A2:A20</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>'
  const source = () => book({ sheets: [{ name: 'S', rows: rows([['State'], ['New']]), tail: ext }, { name: 'Lists', rows: rows([['New'], ['Paid'], ['Sent']]) }] })
  const open = async () => openBook(await source())
  const rule = async (o: Awaited<ReturnType<typeof openBook>>, r: number) => ((await o.engine.call('xlsx.cell', [0, r, 0])) as any)?.validation
  const set = (o: Awaited<ReturnType<typeof openBook>>, r0: number, r1: number, list: { values: string[] } | null) =>
    o.engine.call('xlsx.sheetOp', [0, { op: 'validate', range: { r0, r1, c0: 0, c1: 0 }, rule: list }])
  const saved = async (o: Awaited<ReturnType<typeof openBook>>) => (await o.save()).text(SHEET)
  const sqrefs = (xml: string) => [...xml.matchAll(/sqref="([^"]*)"|<xm:sqref>([^<]*)<\/xm:sqref>/g)].map((m) => m[1] ?? m[2])

  test('the list shows its button and a value outside it is refused', async () => {
    const o = await open()
    await o.load(1)
    expect(await rule(o, 1)).toMatchObject({ type: 'list', dropdown: true, strict: true, source: 'Lists!$A$1:$A$3' })
    expect(await o.engine.call('xlsx.refused', [0, [{ r: 1, c: 0, input: 'Nonsense' }]])).toBeTruthy()
    expect(await o.engine.call('xlsx.refused', [0, [{ r: 1, c: 0, input: 'Paid' }]])).toBeFalsy()
  })

  test('an edit of another kind leaves the list where it is', async () => {
    const o = await open()
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
    const xml = await saved(o)
    expect(sqrefs(xml)).toEqual(['A3:A21'])
    expect(xml).not.toContain('<dataValidations')
  })

  test('a list set on some of its cells takes them from it: one rule for one cell, and Undo gives them back', async () => {
    const o = await open()
    await set(o, 1, 1, { values: ['Open', 'Closed'] })
    const xml = await saved(o)
    expect(sqrefs(xml)).toEqual(['A2', 'A3:A20'])
    expect(xml).toContain('<formula1>"Open,Closed"</formula1>')
    expect(xml).toContain('<xm:f>Lists!$A$1:$A$3</xm:f>')
    const again = await openBook((await o.save()).blob)
    expect((await rule(again, 1)).values).toEqual(['Open', 'Closed'])
    expect((await rule(again, 2)).source).toBe('Lists!$A$1:$A$3')
    await o.engine.call('xlsx.undo', [])
    const back = await saved(o)
    expect(sqrefs(back)).toEqual(['A2:A20'])
    expect(back).not.toContain('<dataValidations')
  })

  test('a list removed from all of its cells leaves no empty extension list', async () => {
    const o = await open()
    await set(o, 1, 19, null)
    const xml = await saved(o)
    expect(xml).not.toContain('dataValidation')
    expect(xml).not.toContain('extLst')
  })
})

test('the cells without a value anywhere move with their rows and columns, and come back with them (#729)', () => {
  const d = new SheetData()
  d.uncomputed.add(2 * MAX_COL + 1)
  const before = snapshot(d)
  shiftSheet(d, 'S', 'row', 0, 3, [])
  shiftSheet(d, 'S', 'col', 0, 1, [])
  expect([...d.uncomputed]).toEqual([5 * MAX_COL + 2])
  shiftSheet(d, 'S', 'row', 5, -1, [])
  expect([...d.uncomputed]).toEqual([])
  restore(d, before)
  expect([...d.uncomputed]).toEqual([2 * MAX_COL + 1])
})
