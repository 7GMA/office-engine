/** Every header row at the top of a table has the look of the style's first row, and the bands begin below them (#1335) */
import { describe, expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para } from './docx-builder'
import { caret, load, looks, tableAt } from './docx-table-harness'

const fill = (c: string) => `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${c}"/></w:tcPr>`
const cond = (type: string, inner: string) => `<w:tblStylePr w:type="${type}">${inner}</w:tblStylePr>`
const line = (side: string, c: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="${c}"/>`
const STYLE = `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>${cond('firstRow', `<w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:tcBorders>${line('top', '110000')}${line('bottom', '220000')}${line('insideH', '330000')}</w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="1F4E79"/></w:tcPr>`)}${cond('band1Horz', fill('DEEBF7'))}${cond('lastRow', '<w:rPr><w:i/></w:rPr>')}${cond('nwCell', '<w:rPr><w:i/></w:rPr>')}</w:style>`
type Row = [head: boolean | string, ...cells: string[]]
const cell = (t: string) => {
  const [text, x = ''] = t.split('!')
  return `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${x === 'down' ? '<w:vMerge w:val="restart"/>' : x === 'on' ? '<w:vMerge/>' : ''}</w:tcPr>${para(text)}</w:tc>`
}
const table = (rows: Row[], look = '') =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"${look}/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map(([h, ...cells]) => `<w:tr>${h ? `<w:trPr><w:tblHeader${typeof h === 'string' ? ` w:val="${h}"` : ''}/></w:trPr>` : ''}${cells.map(cell).join('')}</w:tr>`).join('')}</w:tbl>`
const open = async (rows: Row[], look = '') => load(await bareDocx(table(rows, look) + para('z'), { styles: STYLE }))
/** each row by its first cell: H the look of a header (its fill, its white bold text), B a band's, - none */
const kinds = (t: Table) =>
  t.rows.map((r) => {
    const c = r.cells.at(-1)!
    const s = (c.blocks[0] as Paragraph).runs.map((x) => (x.t === 'text' ? x.s : {}))[0]
    const white = s?.b === true && s.color === '#ffffff'
    return c.shd === '#1f4e79' ? (white ? 'H' : 'fill only') : white ? 'text only' : c.shd === '#deebf7' ? 'B' : '-'
  }).join('')

const TWO: Row[] = [[true, 'Team', 'Q1'], [true, 'x', 'Planned'], [false, 'a', '1'], [false, 'b', '2'], [false, 'c', '3']]

describe('which rows are the first row', () => {
  for (const [name, rows, want] of [
    ['two header rows', TWO, 'HHB-B'],
    ['three', [[true, 'a', 'b'], [true, 'c', 'd'], [true, 'e', 'f'], [false, 'g', 'h'], [false, 'i', 'j']], 'HHHB-'],
    ['one, or none', [[false, 'a', 'b'], [false, 'c', 'd'], [false, 'e', 'f']], 'HB-'],
    ['a row marked further down, which Word does not repeat', [[true, 'a', 'b'], [false, 'c', 'd'], [true, 'e', 'f'], [false, 'g', 'h']], 'HB-B'],
    ['marked below a row that is not', [[false, 'a', 'b'], [true, 'c', 'd'], [false, 'e', 'f']], 'HB-'],
    ['a mark that says no', [[true, 'a', 'b'], ['0', 'c', 'd'], [false, 'e', 'f']], 'HB-'],
  ] as [string, Row[], string][])
    test(name, async () => {
      const d = await open(rows)
      expect(kinds(tableAt(d.blocks))).toBe(want)
      d.close()
    })

  test('a table that does not set its first row apart has none', async () => {
    const d = await load(await bareDocx(table(TWO).replace('w:firstRow="1"', 'w:firstRow="0"') + para('z'), { styles: STYLE }))
    expect(kinds(tableAt(d.blocks))).toBe('B-B-B')
    d.close()
  })
})

test('lines at the edges of the header rows, and between them; the corner is in each', async () => {
  const d = await load(await bareDocx(table(TWO).replace('w:firstColumn="0"', 'w:firstColumn="1"') + para('z'), { styles: STYLE }))
  const t = tableAt(d.blocks)
  const at = (r: number) => [t.rows[r].cells[1].borders.t, t.rows[r].cells[1].borders.b].map((x) => x?.slice(-7))
  expect([at(0), at(1), at(2)]).toEqual([['#110000', '#330000'], ['#330000', '#220000'], ['#220000', undefined]])
  expect(t.rows.map((r) => (r.cells[0].blocks[0] as Paragraph).runs.map((x) => x.t === 'text' && !!x.s.i)[0])).toEqual([true, true, false, false, false])
  d.close()
})

test('a cell merged over both header rows', async () => {
  const d = await open([[true, 'Team!down', 'Q1'], [true, '!on', 'Planned'], [false, 'a', '1'], [false, 'b', '2']])
  const t = tableAt(d.blocks)
  expect(kinds(t)).toBe('HHB-')
  expect(t.rows[0].cells[0]).toMatchObject({ shd: '#1f4e79', rowSpan: 2, borders: { t: '0.5pt solid #110000', b: '0.5pt solid #220000' } })
  d.close()
})

describe('after a command, the page shows what the saved file shows', () => {
  for (const [name, at, op, want] of [
    ['a row put in below the header rows', '0.1.0.0', 'rowBelow', 'HHHB-B'],
    ['a row put in between them', '0.0.0.0', 'rowBelow', 'HHHB-B'],
    ['a row of the body put in', '0.2.0.0', 'rowBelow', 'HHB-B-'],
    ['the second header row deleted', '0.1.0.0', 'delRow', 'HB-B'],
    ['the first header row deleted', '0.0.0.0', 'delRow', 'HB-B'],
    ['a column put in', '0.1.0.0', 'colRight', 'HHB-B'],
  ] as const)
    test(name, async () => {
      const d = await open(TWO)
      d.ed.input.sel = () => caret(at)
      expect(d.ed.tableOp(op)).toBe(true)
      await d.settle()
      const again = await d.reopen()
      // (a new cell has no text to look at)
      if (!name.includes('put in')) expect(kinds(tableAt(d.blocks))).toBe(want)
      expect(tableAt(d.blocks).rows.map((r) => r.cells[0].shd)).toEqual([...want].map((k) => ({ H: '#1f4e79', B: '#deebf7' })[k]))
      expect(looks(tableAt(d.blocks))).toEqual(looks(tableAt(again.blocks)))
      d.ed.undo()
      await d.settle()
      expect(kinds(tableAt(d.blocks))).toBe('HHB-B')
      d.close()
      again.close()
    })
})
