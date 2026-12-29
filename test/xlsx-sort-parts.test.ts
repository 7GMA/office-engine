/** What a sort takes along with the rows: conditional formats on some of the cells, beside links and validations (#358) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { BlockOut } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
let priority = 0
const cf = (sqref: string, formula: string) => `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" dxfId="0" priority="${++priority}"><formula>${formula}</formula></cfRule></conditionalFormatting>`
const GRID: CellSpec[][] = [['d', 4], ['z', 99], ['b', 2], ['a', 1]]
const make = (tail: string, grid = GRID, hidden?: number) => {
  const xml = rows(grid)
  return book({ styles: STYLES, sheets: [{ name: 'S', rows: hidden === undefined ? xml : xml.replace(`<row r="${hidden}"`, `<row r="${hidden}" hidden="1"`), tail }] })
}
const sort = (o: Opened, r0: number, r1: number, desc = false) => o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0, c0: 0, r1, c1: 1 }, col: 0, desc }])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [] as never)
const redo = (o: Opened) => o.engine.call('xlsx.redo', [] as never)
const rules = (xml: string) => [...xml.matchAll(/<conditionalFormatting sqref="([^"]*)".*?<formula>(.*?)<\/formula>/g)].map((m) => `${m[1]}: ${m[2]}`)
const saved = async (o: Opened) => rules(await (await o.save()).text('xl/worksheets/sheet1.xml'))
/** the cells that are coloured */
const pink = async (o: Opened) => {
  const b = (await o.engine.call('xlsx.block', [0, 0, 20, true])) as BlockOut
  return b.rows.flatMap((r) => (r.cf ?? []).flatMap(([a, z]) => Array.from({ length: Math.min(z, 5) - a + 1 }, (_, i) => 'ABCDEF'[a + i] + (r.r + 1)))).join(' ')
}
const names = async (o: Opened) => (await Promise.all(GRID.map((_, r) => o.shown(0, r, 0)))).join('')

describe('conditional formats in a sort', () => {
  test('one on a single cell goes with its row, its formula too; undone and done again', async () => {
    const o = await openBook(await make(cf('A1', 'B1&gt;3')))
    expect(await pink(o)).toBe('A1')
    await sort(o, 0, 3)
    expect(await names(o)).toBe('abdz')
    expect(await pink(o)).toBe('A3')
    expect(await saved(o)).toEqual(['A3: B3&gt;3'])
    await undo(o)
    expect([await names(o), await pink(o), ...(await saved(o))]).toEqual(['dzba', 'A1', 'A1: B1&gt;3'])
    await redo(o)
    expect([await pink(o), ...(await saved(o))]).toEqual(['A3', 'A3: B3&gt;3'])
    // it computes on from where it is
    await o.set(0, 'B3', '1')
    expect(await pink(o)).toBe('')
    const again = await openBook((await o.save()).blob)
    expect(await pink(again)).toBe('')
    await again.set(0, 'B3', '9')
    expect(await pink(again)).toBe('A3')
  })

  test('one on all the rows sorted, and one beside them, are as they were, to the byte', async () => {
    const o = await openBook(await make(cf('A1:B4', '$B1&gt;3') + cf('D1', 'B1&gt;3') + cf('A6', 'TRUE')))
    await sort(o, 0, 3)
    expect(await saved(o)).toEqual(['A1:B4: $B1&gt;3', 'D1: B1&gt;3', 'A6: TRUE'])
    expect(await pink(o)).toBe('A3 B3 A4 B4 A6')
  })

  test('one on some of the rows is on the same cells after it, on one element; its columns outside the sort stay', async () => {
    // rows 1 and 2 (d, z), columns A to C of which A and B are sorted
    const o = await openBook(await make(cf('A1:C2', '$B1&gt;0')))
    await sort(o, 0, 3)
    expect(await names(o)).toBe('abdz')
    const [rule, ...more] = await saved(o)
    expect(more).toEqual([])
    expect(rule.split(': ')[0].split(' ').sort()).toEqual(['A3:B4', 'C1:C2'])
    // (written for its first cell, C1)
    expect(rule.split(': ')[1]).toBe('$B1&gt;0')
    expect(await pink(o)).toBe('C1 C2 A3 B3 A4 B4')
  })

  test('a row hidden by hand stays with what it holds, its conditional format too', async () => {
    const o = await openBook(await make(cf('A2', 'TRUE') + cf('A4', 'TRUE'), GRID, 2))
    await sort(o, 0, 3)
    expect(await names(o)).toBe('azbd')
    expect(await saved(o)).toEqual(['A2: TRUE', 'A1: TRUE'])
  })

  test('where the formula would read above the first row, the rule stays on its cells', async () => {
    const grid: CellSpec[][] = [['c', 1], ['b', 2], ['a', 3]]
    const o = await openBook(await make(cf('A3', 'B1=1'), grid))
    await sort(o, 0, 2)
    expect(await saved(o)).toEqual(['A3: B1=1'])
  })

  test('one that would be scattered over more than 1,000 places stays', async () => {
    const n = 4000
    // every second row goes to the front: the first half of the rows ends on every second row
    const grid = Array.from({ length: n }, (_, i): CellSpec[] => [i < n / 2 ? i * 2 : (i - n / 2) * 2 + 1, i])
    const o = await openBook(await make(cf(`A1:A${n / 2}`, 'B1&gt;0') + cf('A2', 'B2&gt;0'), grid))
    await sort(o, 0, n - 1)
    expect(await saved(o)).toEqual([`A1:A${n / 2}: B1&gt;0`, 'A3: B3&gt;0'])
  })

  test('a colour scale on some of the cells stays one scale; a rule of the extension list goes too', async () => {
    const scale = '<conditionalFormatting sqref="B1:B2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>'
    const ext =
      '<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
      '<x14:cfRule type="expression" priority="2" id="{00000000-0000-0000-0000-000000000001}"><xm:f>B1&gt;3</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
    const o = await openBook(await make(scale + ext))
    await sort(o, 0, 3)
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml.match(/<conditionalFormatting /g)).toHaveLength(1)
    expect(xml).toContain('<conditionalFormatting sqref="B3:B4">')
    expect(xml).toContain('<xm:f>B3&gt;3</xm:f>')
    expect(xml).toContain('<xm:sqref>A3</xm:sqref>')
  })
})

test('the steps of the issue: a hidden row stays, the link and the list go with their cell', async () => {
  const o = await openBook(await make('<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>"b,c"</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" location="S!B1" tooltip="for d"/></hyperlinks>', GRID, 2))
  await sort(o, 0, 3)
  expect(await names(o)).toBe('azbd')
  const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
  expect(xml).toContain('<hyperlink ref="A4" location="S!B1" tooltip="for d"/>')
  expect(xml).toContain('sqref="A4"')
})

test('in a shared room both copies have the rule on the same cells, also undone after another edit', async () => {
  const hub = new CollabHub()
  const file = await make(cf('A1', 'B1&gt;3'))
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await new Promise((r) => setTimeout(r, 30))
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 'sorted', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a.collab.session.idle(), b.collab.session.idle()])
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  const both = async () =>
    Promise.all([a, b].map(async ({ client }) => {
      const zip = await ZipArchive.open(await openSource(await client.call('save')))
      return rules(new TextDecoder().decode(await zip.bytes('xl/worksheets/sheet1.xml'))).join()
    }))
  await settle()
  // at one moment: a value typed by one, the sort by the other
  await Promise.all([a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 1 }, col: 0 }), b.client.call('xlsx.set', 0, [{ r: 5, c: 4, input: 'x' }])])
  await settle()
  expect(await both()).toEqual(['A3: B3&gt;3', 'A3: B3&gt;3'])
  await b.client.call('xlsx.set', 0, [{ r: 6, c: 4, input: 'y' }])
  await settle()
  await a.client.call('xlsx.undo')
  await settle()
  expect(await both()).toEqual(['A1: B1&gt;3', 'A1: B1&gt;3'])
  a.collab.close()
  b.collab.close()
})
