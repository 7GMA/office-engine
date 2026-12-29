/** "Download as → Web page" of a sheet: its cells are links where the sheet's are (#400) */
import { expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DocumentClient } from '../src/core/worker/client'
import type { Merge, WorkbookMeta } from '../src/core/xlsx/types'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { book, openBook, rows } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LINKS = ['https://site.test/?a=1&b=2', 'javascript:alert(1)', 'https://merged.test/', 'https://first.test/', 'https://last.test/']

/** the cells of the first column, as a web page or as paper has them */
async function cellsOf(web: boolean) {
  const o = await openBook(
    await book({
      sheets: [
        {
          name: 'S',
          rows: rows([
            ['site'],
            ['script'],
            ['place'],
            ['merged'],
            ['two'],
            [{ f: 'HYPERLINK("https://site.test/"&B6,"formula")', v: 'formula' }, 7],
            [{ f: 'HYPERLINK("#Other!A1","there")', v: 'there' }],
            ['see www.site.test/x, or ann@mail.test.'],
            ['plain <b>'],
          ]),
          tail:
            '<mergeCells count="1"><mergeCell ref="A4:B4"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId2"/><hyperlink ref="A3" location="Other!A1"/>' +
            '<hyperlink ref="A4:B4" r:id="rId3"/><hyperlink ref="A5" r:id="rId4"/><hyperlink ref="A5" r:id="rId5"/></hyperlinks>',
        },
        { name: 'Other', rows: rows([[1]]) },
      ],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${LINKS.map((to, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/hyperlink" Target="${to.replace(/&/g, '&amp;')}" TargetMode="External"/>`).join('')}</Relationships>`,
      },
    }),
  )
  const client = { call: (method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) } as unknown as DocumentClient
  const meta = { sheets: [], styles: [{}], formats: [], baseFont: {} } as unknown as WorkbookMeta
  const merges: Merge[] = [{ r0: 3, c0: 0, r1: 3, c1: 1 }]
  const out = await sheetPrintable(client, () => 0, { rows: 9, cols: 2, rowAxis: new Axis(20), colAxis: new Axis(64), merges, colStyles: [], gridLines: true, done: true }, meta, en, undefined, web)
  return [...renderToStaticMarkup(out.node as never).matchAll(/<tr[^>]*><td[^>]*>(.*?)<\/td>/g)].map((x) => x[1])
}

test('links of the file, of formulas and in a text, those a browser may open', async () => {
  expect(await cellsOf(true)).toEqual([
    '<a href="https://site.test/?a=1&amp;b=2">site</a>',
    'script',
    'place',
    '<a href="https://merged.test/">merged</a>',
    '<a href="https://last.test/">two</a>',
    '<a href="https://site.test/7">formula</a>',
    'there',
    'see <a href="https://www.site.test/x" class="de-xlink">www.site.test/x</a>, or <a href="mailto:ann@mail.test" class="de-xlink">ann@mail.test</a>.',
    'plain &lt;b&gt;',
  ])
})

test('on paper there are none', async () => {
  expect((await cellsOf(false)).join('')).not.toContain('<a')
})
