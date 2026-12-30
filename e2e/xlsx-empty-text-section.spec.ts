/** a section of a number format that is an empty text (`""`) shows nothing (#1300) */
import { expect, test } from 'bun:test'
import { book, rows, type CellSpec } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="#,##0;-#,##0;&quot;&quot;"/></numFmts>' +
  '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('a zero hidden by `""` is an empty cell, before and after a number is typed in it', async () => {
  const n = (v: number): CellSpec => ({ s: 1, v })
  const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([['Sold', n(1250), n(-40), n(0)], ['Sum', { f: 'SUM(B1:D1)', v: 1210 }, { f: 'TEXT(D1,"0;-0;""""")&"!"', v: '!' }]]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.waitShown('B1', '1,250')
  expect([await v.shown('C1'), await v.shown('D1'), await v.shown('B2')]).toEqual(['-40', '', '1210'])
  await v.typeCell('D1', '7')
  await v.waitShown('D1', '7')
  await v.waitShown('C2', '7!')
  await v.typeCell('D1', '0')
  await v.waitShown('C2', '!')
  expect(await v.shown('D1')).toBe('')
  await v.clickCell('D1')
  await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value === '0')
  expect(v.errors).toEqual([])
})
