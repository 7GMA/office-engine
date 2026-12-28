/**
 * A sheet added after one was deleted takes the file name the deleted sheet had. Nothing of the deleted one is its own.
 */
import { describe, expect, test } from 'bun:test'
import { transformX, type XOp } from '../src/collab/xlsx-ops'
import { cutEdited, pendingCut } from '../src/core/xlsx/clip'
import type { DocComment } from '../src/core/comments'
import { assertPackageClosed } from './package-closed'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const PATH = 'xl/worksheets/sheet2.xml'

/** two sheets; the second with everything a sheet can carry */
const rich = () =>
  book({
    sheets: [
      { name: 'One', rows: rows([['one']]) },
      {
        name: 'Two',
        head: '<sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="30"/><cols><col min="1" max="1" width="40" customWidth="1"/></cols>',
        rows: '<row r="1" ht="50" customHeight="1"><c r="A1" t="inlineStr"><is><t>head</t></is></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row>',
        tail:
          '<sheetProtection sheet="1"/><autoFilter ref="A1:A2"/><mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>' +
          '<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>' +
          '<dataValidations count="1"><dataValidation type="list" sqref="C1:C9"><formula1>"a,b"</formula1></dataValidation></dataValidations>' +
          '<pageSetup orientation="landscape" r:id="rId2"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      },
    ],
    types: `<Override PartName="/xl/tables/table1.xml" ContentType="${SML}.table+xml"/><Default Extension="bin" ContentType="${SML}.printerSettings"/>`,
    parts: {
      'xl/worksheets/_rels/sheet2.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="${REL}/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="E1:E3"><autoFilter ref="E1:E3"/><tableColumns count="1"><tableColumn id="1" name="Column1"/></tableColumns></table>`,
      'xl/printerSettings/printerSettings1.bin': new Uint8Array([1, 2, 3]),
    },
  })

const deleteAndAdd = async (o: Opened) => {
  await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 1 }])
  await o.engine.call('xlsx.bookOp', [{ op: 'add', after: 0, name: 'Two' }])
  await o.load(1)
}

/** what the engine tells the view of sheet 1 */
const told = (o: Opened) => o.events.filter((e) => e.event === 'xlsx:progress' && e.data.sheet === 1 && e.data.colInfo !== undefined).at(-1)!.data

const comment = (o: Opened, id: string, more: object) => o.engine.call('comments.set', [id, { id, author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z', ...more }])

describe('a new sheet with the file name of a deleted one', () => {
  test('has nothing of it: here, and in the file', async () => {
    const src = await rich()
    const o = await openBook(src)
    await o.load(1)
    await comment(o, 'old', { text: 'old', at: { sheet: PATH, r: 0, c: 0 } })
    await deleteAndAdd(o)

    // as a new sheet of a workbook that never had another
    const fresh = await openBook(await book({ sheets: [{ name: 'One', rows: rows([['one']]) }] }))
    await fresh.engine.call('xlsx.bookOp', [{ op: 'add', after: 0, name: 'Two' }])
    await fresh.load(1)
    expect(told(o)).toEqual(told(fresh))
    const strip = async (x: Opened) => {
      const b: any = await x.engine.call('xlsx.block', [1, 0, 9])
      return { rows: b.rows, cf: b.cf }
    }
    expect(await strip(o)).toEqual(await strip(fresh))

    const saved = await o.save()
    await assertPackageClosed(saved.blob, src)
    expect(await saved.text(PATH)).toBe(await (await fresh.save()).text(PATH))
    expect(saved.paths.filter((p) => /sheet2\.xml\.rels|tables|printerSettings|comments|vml/i.test(p))).toEqual([])
  })

  test('takes comments: saved and opened again, the thread, its author and the note shape are there', async () => {
    const src = await book({ sheets: [{ name: 'One', rows: rows([['one']]) }, { name: 'Two', rows: rows([['two']]) }] })
    const first = await openBook(src)
    await comment(first, 'old', { text: 'on the deleted sheet', at: { sheet: PATH, r: 0, c: 0 } })
    const had = (await first.save()).blob

    const o = await openBook(had)
    await deleteAndAdd(o)
    await comment(o, 'root', { text: 'on the new sheet', at: { sheet: PATH, r: 2, c: 1 } })
    await comment(o, 'reply', { author: { name: 'Bo' }, text: 'answer', parent: 'root' })
    const saved = await o.save()
    await assertPackageClosed(saved.blob, had)
    const vml = saved.paths.filter((p) => p.endsWith('.vml'))
    expect(vml).toHaveLength(1)
    expect(await saved.text(vml[0])).toContain('<x:Row>2</x:Row><x:Column>1</x:Column>')

    const again = await openBook(saved.blob)
    const list = (await again.engine.call('comments.list', [])) as DocComment[]
    expect(list.map((c) => [c.author.name, c.text, !!c.parent, c.parent ? undefined : c.at])).toEqual([
      ['Ann', 'on the new sheet', false, { sheet: PATH, r: 2, c: 1 }],
      ['Bo', 'answer', true, undefined],
    ])
    expect(list[1].parent).toBe(list[0].id)
  })

  test('is not filled with the rows of a text file that was being imported into the deleted one', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'One', rows: rows([['one']]) }] }))
    await o.engine.call('xlsx.import', [0, new Blob(['a,b\n1,2\n']), 'data.csv'])
    await o.load(1)
    await deleteAndAdd(o)
    expect(await o.shown(1, 0, 0)).toBe('')
    expect((await (await o.save()).text(PATH))).toContain('<sheetData/>')
  })

  test('is not what another copy of a room asked to do with the deleted one', () => {
    const gone: XOp = { t: 'book', id: 'a:1', op: { op: 'delete', path: PATH } }
    for (const op of [{ op: 'delete', path: PATH }, { op: 'rename', path: PATH, name: 'X' }, { op: 'duplicate', path: PATH }, { op: 'move', path: PATH, to: 0 }] as const)
      expect(transformX({ t: 'book', id: 'b:1', op }, gone)).toBeNull()
    // (a sheet added there is still added: only its place was said by the deleted one)
    const add: XOp = { t: 'book', id: 'b:2', op: { op: 'add', after: PATH } }
    expect(transformX(add, gone)).toBe(add)
  })

  test('is not where cells cut from the deleted one were', () => {
    const cut = pendingCut([[[0, '1', 0]]], PATH, 'Two', 0, 0)
    const next = cutEdited(cut, { sheet: 0, range: { r0: 0, c0: 0, r1: 0, c1: 0 }, relocated: { kind: 'drop', sheet: PATH, order: ['One', 'Two'] } }, [{ path: 'xl/worksheets/sheet1.xml', name: 'One' }])
    expect([next.sheet, next.at]).toEqual(['', null])
  })
})
