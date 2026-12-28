/** cells pasted into a table fill its cells (#340) */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table, TableCell } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { fillCells, gridOf, mergeCells, newTable, type CellSeed } from '../src/react/docx/tables'
import { bareDocx, para as docxPara, table } from './docx-builder'

let pid = 5_000_000
const para = (text = ''): Paragraph => ({ t: 'p', ps: {}, runs: text ? [{ t: 'text', text, s: {} }] : [], pid: pid++ })
const mk = () => para()
const textOf = (b: Block) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'box' ? '□' : '·')).join('') : `[${b.t}]`)
const said = (t: Table) => t.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join('|')).join(';')

/** a table with "r.c" in every cell */
function grid(rows: number, cols: number): Table {
  const t = newTable(rows, cols, 300, mk)
  t.rows.forEach((row, ri) => row.cells.forEach((c, ci) => (c.blocks = [para(`${ri}.${ci}`)])))
  return t
}
const seed = (text: string, colSpan = 1, rowSpan = 1): CellSeed => ({ blocks: text ? [para(text)] : [], colSpan, rowSpan })
const put = (_: TableCell, blocks: Block[]) => (blocks.length ? blocks : [para()])
const fill = (t: Table, r: number, g: number, ...rows: (string | CellSeed)[][]) => fillCells(t, r, g, rows.map((x) => x.map((c) => (typeof c === 'string' ? seed(c) : c))), mk, put)

describe('a block of cells put in a table', () => {
  test('takes the place of its cells; the others are the same objects', () => {
    const t = grid(3, 3)
    const f = fill(t, 1, 1, ['a', ''], ['b', 'c'])!
    expect(said(f.t)).toBe('0.0|0.1|0.2;1.0|a|;2.0|b|c')
    expect(f.at).toEqual([2, 2])
    expect(f.t.rows[0]).toBe(t.rows[0])
    expect(f.t.rows[1].cells[0]).toBe(t.rows[1].cells[0])
    expect(said(t)).toBe('0.0|0.1|0.2;1.0|1.1|1.2;2.0|2.1|2.2')
  })

  test('rows and columns are added for what does not fit; the table keeps its width', () => {
    const f = fill(grid(2, 2), 1, 1, ['a', 'b'], ['c', 'd'], ['e'])!
    expect(said(f.t)).toBe('0.0|0.1|;1.0|a|b;|c|d;|e|')
    expect(f.t.cols.reduce((a, b) => a + b, 0)).toBeCloseTo(300, 0)
    expect(gridOf(f.t).cells.length).toBe(12)
    expect(fill(grid(1, 2), 0, 1, Array(63).fill('x'))).toBeNull()
    expect(fill(grid(1, 2), 0, 0, [])).toBeNull()
  })

  test('merged cells: all that lands in one is in it, the places a pasted one covers are emptied', () => {
    const t = mergeCells(grid(3, 3), { r0: 0, g0: 0, r1: 1, g1: 1 })!
    expect(said(fill(t, 0, 0, ['a', 'b', 'c'], ['d', '', 'f'], ['g', 'h', 'i'])!.t)).toBe('a/b/d|c;f;g|h|i')
    // (from the row before the last: the merged cell does not reach the rows added)
    const low = mergeCells(grid(2, 3), { r0: 0, g0: 1, r1: 1, g1: 1 })!
    expect(said(fill(low, 1, 2, ['a'], ['b'])!.t)).toBe('0.0|0.1/1.1|0.2;1.0|a;||b')
    expect(said(fill(grid(3, 3), 0, 0, [seed('a', 2, 2), 'b'], ['c'], ['d', 'e', 'f'])!.t)).toBe('a||b;||c;d|e|f')
  })

  test('where a row has no cell, the one beside it takes the text', () => {
    const t = grid(2, 3)
    t.rows[1] = { ...t.rows[1], before: 1, cells: t.rows[1].cells.slice(1) }
    expect(said(fill(t, 0, 0, ['a', 'b', 'c'], ['d', 'e', 'f'])!.t)).toBe('a|b|c;d/e|f')
    const short = grid(2, 3)
    short.rows[1].cells.pop()
    expect(said(fill(short, 0, 1, ['a', 'b'], ['c', 'd'])!.t)).toBe('0.0|a|b;1.0|c/d')
  })
})

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}
type Doc = Awaited<ReturnType<typeof load>>
const tableIn = (d: Doc) => d.st.blocks.find((b): b is Table => b.t === 'tbl')!
const idle = async (d: Doc) => {
  do await new Promise((r) => setTimeout(r, 2))
  while (d.ed.busy)
}
async function paste(d: Doc, pa: string, html: string) {
  d.ed.pasteRich({ a: { pa, o: 0 }, f: { pa, o: 0 } }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await idle(d)
}
/** what the saved file has, read again */
async function saved(d: Doc) {
  const re = await load(await d.client.call('save'))
  const t = tableIn(re)
  re.client.destroy()
  return t
}

describe('a paste into a table of a document', () => {
  test('is saved as it is shown; undone, the file has what it had; the paragraphs keep their cell’s properties', async () => {
    const d = await load(await bareDocx(docxPara('top') + table([['A', 'B'], ['C', 'D']]).replace(docxPara('B'), docxPara('B', '<w:jc w:val="right"/>')) + docxPara('end')))
    const was = said(tableIn(d))
    await paste(d, '1.0.0.0', '<table><tr><td>1</td><td><b>2</b></td></tr><tr><td><a href="https://example.com/">3</a></td><td>4<br>5</td></tr><tr><td>6</td></tr></table>')
    const now = '1|2;3|4/5;6|'
    expect(said(tableIn(d)).replace('\n', '/')).toBe(now)
    const t = await saved(d)
    expect(said(t).replace('\n', '/')).toBe(now)
    const two = t.rows[0].cells[1].blocks[0] as Paragraph
    expect(two.ps.align).toBe('right')
    expect(two.runs.map((r) => (r.t === 'text' ? [r.text, r.s.b] : []))).toEqual([['2', true]])
    expect((t.rows[1].cells[0].blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.href : ''))).toEqual(['https://example.com/'])
    expect(d.ed.canUndo).toBe(true)
    d.ed.undo()
    expect(d.ed.canUndo).toBe(false)
    await idle(d)
    expect(said(tableIn(d))).toBe(was)
    expect(said(await saved(d))).toBe(was)
    d.ed.redo()
    await idle(d)
    expect(said(await saved(d)).replace('\n', '/')).toBe(now)
    d.client.destroy()
  })

  test('random pastes, merges and undos: the file has what is shown', async () => {
    let s = 7
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    for (let round = 0; round < 6; round++) {
      const d = await load(await bareDocx(docxPara('top') + table([['A', 'B', 'C'], ['D', 'E', 'F'], ['G', 'H', 'I']]) + docxPara('end')))
      for (let k = 0; k < 8; k++) {
        const t = tableIn(d)
        const cells = t.rows.flatMap((r, ri) => r.cells.map((_, ci) => `1.${ri}.${ci}.0`))
        const [a, b] = [cells[rnd(cells.length)], cells[rnd(cells.length)]]
        const what = rnd(5)
        if (what < 3) await paste(d, a, `<table>${Array.from({ length: 1 + rnd(3) }, (_, r) => `<tr>${Array.from({ length: 1 + rnd(3) }, (_, c) => `<td${rnd(5) ? '' : ' colspan="2"'}${rnd(5) ? '' : ' rowspan="2"'}>${rnd(4) ? `${k}${r}${c}` : ''}</td>`).join('')}</tr>`).join('')}</table>`)
        else if (what === 3) {
          d.ed.input.lastSel = { a: { pa: a, o: 0 }, f: { pa: b, o: 0 } }
          d.ed.mergeCells()
        } else d.ed.undo()
        await idle(d)
        expect(said(await saved(d))).toBe(said(tableIn(d)))
      }
      while (d.ed.canUndo) d.ed.undo()
      await idle(d)
      expect(said(await saved(d))).toBe('A|B|C;D|E|F;G|H|I')
      d.client.destroy()
    }
  }, 30_000)

  test('a table that holds text that is read only is not filled: the cells are text, as before', async () => {
    const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    const d = await load(await bareDocx(docxPara('top') + table([['A', 'B']]).replace(docxPara('B'), field) + docxPara('end')))
    await paste(d, '1.0.0.0', '<table><tr><td>1</td><td>2</td></tr></table>')
    expect(said(tableIn(d))).toBe('1\t2A|···one/two·')
    d.client.destroy()
  })
})
