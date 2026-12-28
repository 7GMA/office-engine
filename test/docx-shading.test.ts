/** Cells, paragraphs and runs shaded with a pattern (#776) */
import { expect, test } from 'bun:test'
import { DocxDocument } from '../src/core/docx/parser'
import { readDocx } from '../src/core/docx/layout'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { shdFill } from '../src/core/legacy/doc/props'
import { bareDocx, para, table, type DocxParts } from './docx-builder'

async function read(body: string, parts: DocxParts = {}): Promise<Block[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, parts))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return (await readDocx(doc)).blocks
}
const shd = (val: string | undefined, color = 'auto', fill = 'auto') => `<w:shd${val === undefined ? '' : ` w:val="${val}"`} w:color="${color}" w:fill="${fill}"/>`
/** the color each shading shows in a cell */
async function shown(list: string[]): Promise<(string | undefined)[]> {
  const t = (await read(table(list.map(() => ['x']), { tcPr: (r) => list[r] }))).find((b): b is Table => b.t === 'tbl')!
  return t.rows.map((r) => r.cells[0].shd)
}

test('a pattern shows the mix of its two colors, auto being black on white (#776)', async () => {
  expect(await shown([shd('pct10'), shd('pct25'), shd('pct75'), shd('diagStripe'), shd('pct50', 'FF0000', 'FFFF00'), shd('clear', 'auto', 'D9D9D9'), shd('solid', 'D9D9D9')])).toEqual(['#e6e6e6', '#bfbfbf', '#404040', '#bfbfbf', '#ff8000', '#d9d9d9', '#d9d9d9'])
  // the names of twelve and a half percent, and so on, are cut
  expect(await shown([shd('pct5'), shd('pct12'), shd('pct37'), shd('pct62'), shd('pct87'), shd('pct95')])).toEqual(['#f2f2f2', '#dfdfdf', '#9f9f9f', '#606060', '#202020', '#0d0d0d'])
  // one of the two colors
  expect(await shown([shd('pct20', 'FF0000'), shd('pct20', 'auto', 'FFFF00'), '<w:shd w:val="pct25"/>'])).toEqual(['#ffcccc', '#cccc00', '#bfbfbf'])
  // solid: the color alone, whatever the fill
  expect(await shown([shd('solid'), shd('solid', '00B050', 'FFFF00')])).toEqual(['#000000', '#00b050'])
})

test('no pattern, or none Word knows: the fill, as before', async () => {
  expect(await shown([shd('clear', 'FF0000', 'BDD7EE'), shd('nil'), shd('clear'), shd(undefined, 'auto', 'DDEBF7'), shd('waves', '000000', 'E2EFDA'), shd('pct', '000000', 'FFE699'), shd('pct0', '000000', 'FFE699'), shd('pct1e2', '000000')])).toEqual(['#bdd7ee', undefined, undefined, '#ddebf7', '#e2efda', '#ffe699', '#ffe699', undefined])
  expect(await shown([shd('pct999', '123456'), shd('pct25', 'zz', 'url(x)')])).toEqual(['#123456', '#bfbfbf'])
})

test('stripes and crosses are as light as those of a DOC file', async () => {
  const names = ['horzStripe', 'vertStripe', 'reverseDiagStripe', 'diagStripe', 'horzCross', 'diagCross']
  const all = [...names, ...names.map((n) => `thin${n[0].toUpperCase()}${n.slice(1)}`)]
  const doc = all.map((_, i) => `#${shdFill('C00000', 'FFF2CC', 14 + i).toLowerCase()}`)
  expect(await shown(all.map((n) => shd(n, 'C00000', 'FFF2CC')))).toEqual(doc)
  expect(await shown(['pct10', 'pct50', 'pct62'].map((n) => shd(n, 'C00000', 'FFF2CC')))).toEqual([3, 8, 51].map((i) => `#${shdFill('C00000', 'FFF2CC', i).toLowerCase()}`))
})

test('paragraphs, runs, paragraph styles and table styles', async () => {
  const styles =
    `<w:style w:type="paragraph" w:styleId="Box"><w:name w:val="Box"/><w:pPr>${shd('pct20')}</w:pPr></w:style>` +
    `<w:style w:type="table" w:styleId="Form"><w:name w:val="Form"/><w:tblStylePr w:type="firstRow"><w:tcPr>${shd('pct25')}</w:tcPr></w:tblStylePr></w:style>`
  const form = table([['a', 'b'], ['c', 'd']], { tcPr: (r, c) => (r + c ? '' : shd('pct10')) }).replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="Form"/>').replace('</w:tblPr>', '<w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr>')
  const [p, styled, t] = (await read(`<w:p><w:pPr>${shd('pct20')}</w:pPr><w:r><w:rPr>${shd('pct50', '0000FF', 'FFFFFF')}</w:rPr><w:t>x</w:t></w:r></w:p>` + para('y', '<w:pStyle w:val="Box"/>') + form, { styles })) as [Paragraph, Paragraph, Table]
  expect(p.ps.shd).toBe('#cccccc')
  expect(p.runs[0].t === 'text' && p.runs[0].s.shd).toBe('#8080ff')
  expect(styled.ps.shd).toBe('#cccccc')
  expect(t.rows.map((r) => r.cells.map((c) => c.shd))).toEqual([['#e6e6e6', '#bfbfbf'], [undefined, undefined]])
})
