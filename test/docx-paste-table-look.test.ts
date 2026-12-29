/** A table pasted into a document: the lists and headings in its cells, their colors and the widths of its columns (#747) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { htmlToParas } from '../src/core/html'
import type { Paragraph, StyleInfo, Table } from '../src/core/docx/types'
import { columnsIn, shareWidth, tableFromRows } from '../src/react/docx/tables'
import { bareDocx, para, table } from './docx-builder'
import { caret, load, tableAt, textOf } from './docx-table-harness'

const ISSUE = '<table><colgroup><col style="width:300px"><col style="width:80px"></colgroup><tr><td style="background-color:#ffff00"><ol><li>Check</li><li>Sign</li></ol></td><td style="background-color:#00ff00"><ul><li>Done</li></ul></td></tr></table>'

async function pasted(html: string, body = para('x'), pa = '0', parts = {}, names: StyleInfo[] = []) {
  const d = await load(await bareDocx(body, parts))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  d.ed.styles = names
  d.ed.pasteRich(caret(pa, 0), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await d.settle()
  return d
}
/** the cells: color, and each paragraph with its marker and the highlight of its text */
const look = (t: Table) => t.rows.map((r) => r.cells.map((c) => [c.shd ?? '', ...c.blocks.map((b) => `${(b as Paragraph).marker?.text ?? ''}${'\t'.repeat((b as Paragraph).ilvl ?? 0)} ${textOf(b)}${(b as Paragraph).runs.some((x) => x.t === 'text' && (x.s.hl || x.s.shd)) ? ' (highlighted)' : ''}`.trim())]))

test('the table of the issue: as shown, in the file, opened again, undone in one step', async () => {
  const d = await pasted(ISSUE)
  const want = [[['#ffff00', '1. Check', '2. Sign'], ['#00ff00', '• Done']]]
  expect(look(tableAt(d.blocks))).toEqual(want)
  const xml = await d.xml()
  expect(xml).not.toContain('w:highlight')
  expect([...xml.matchAll(/w:fill="(\w+)"/g)].map((m) => m[1])).toEqual(['FFFF00', '00FF00'])
  expect(xml.match(/<w:numPr>/g)!.length).toBe(3)
  const [a, b] = [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]))
  expect(a + b).toBe(9360)
  expect(a / b).toBeCloseTo(300 / 80, 1)
  const again = await d.reopen()
  expect(look(tableAt(again.blocks))).toEqual(want)
  again.close()
  d.ed.undo()
  await d.settle()
  expect(d.st.blocks.map(textOf)).toEqual(['x'])
  expect(d.ed.canUndo).toBe(false)
  d.ed.redo()
  await d.settle()
  expect(look(tableAt(d.blocks))).toEqual(want)
  d.close()
})

describe('what cells hold', () => {
  test('a list in a list, text after a list, a heading; the caret in a list item or a heading gives them nothing', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:rPr><w:b/></w:rPr></w:style>'
    const d = await pasted('<table><tr><td><h2>Head</h2><ul><li>a<ul><li>b</li></ul></li></ul><p>after</p></td><td>plain</td></tr></table>', para('x', '<w:pStyle w:val="H2"/>'), '0', { styles }, [{ id: 'H2', name: 'heading 2' }] as StyleInfo[])
    const [head, a, b, after] = tableAt(d.blocks).rows[0].cells[0].blocks as Paragraph[]
    expect([head.sid, head.lst, a.sid, a.lst, b.lst, b.ilvl, after.sid, after.lst]).toEqual(['H2', undefined, 'Normal', 'bullet', 'bullet', 1, 'Normal', undefined])
    const plain = tableAt(d.blocks).rows[0].cells[1].blocks[0] as Paragraph
    expect([plain.sid, plain.lst]).toEqual(['Normal', undefined])
    const xml = await d.xml()
    // (the paragraph pasted into, on both sides of the table, and the heading)
    expect(xml.match(/<w:pStyle w:val="H2"\/>/g)!.length).toBe(3)
    d.close()
  })

  test('the color of a row, of a part and of the table is that of the cells without one; white over one is none', async () => {
    const d = await pasted('<table bgcolor="#ff0000"><thead style="background-color:#00ff00"><tr><td>a</td></tr></thead><tr><td>b</td></tr><tr style="background-color:#0000ff"><td>c</td><td style="background-color:#ffffff">d</td></tr></table>')
    expect(look(tableAt(d.blocks))).toEqual([[['#00ff00', 'a'], ['#00ff00', '']], [['#ff0000', 'b'], ['#ff0000', '']], [['#0000ff', 'c'], ['', 'd']]].map((r, i) => (i < 2 ? [r[0], ['', '']] : r)))
    d.close()
  })

  test('text marked in a cell stays marked; light text on a dark cell has no background of its own', async () => {
    const d = await pasted('<table><tr><td style="background-color:#000080"><span style="color:#ffffff">light</span></td><td><span style="background-color:#ffff00">marked</span></td></tr></table>')
    expect(look(tableAt(d.blocks))).toEqual([[['#000080', 'light'], ['', 'marked (highlighted)']]])
    d.close()
  })
})

describe('the widths of the columns', () => {
  const cols = (html: string) => htmlToParas(html, false, { tables: true, paste: true, cells: true })[0].cols
  test('are read of <col>, of <colgroup>, of the cells of one column; in points, or parts', () => {
    expect(cols('<table><col width="100"><col span="2" style="width:30pt"><tr><td>a</td></tr></table>')).toEqual([{ pt: 75 }, { pt: 30 }, { pt: 30 }])
    expect(cols('<table><colgroup span="2" width="40"></colgroup><colgroup><col><col width="20%"></colgroup><tr><td>a</td></tr></table>')).toEqual([{ pt: 30 }, { pt: 30 }, {}, { part: 0.2 }])
    expect(cols('<table><tr><td colspan="2" width="500">a</td><td rowspan="2" width="80">b</td></tr><tr><td width="40">c</td><td style="width:25%">d</td></tr></table>')).toEqual([{ pt: 30 }, { part: 0.25 }, { pt: 60 }])
    expect(cols('<table><tr><td>a</td><td width="0">b</td></tr></table>')).toEqual([])
  })

  test('are shared out: the width of the table stays, a column without one takes what is left', () => {
    expect(shareWidth(3, 300)).toEqual([100, 100, 100])
    expect(shareWidth(2, 468, [{ pt: 225 }, { pt: 60 }])).toEqual([369.47, 98.53])
    expect(shareWidth(3, 400, [{ pt: 100 }, {}, { part: 0.25 }])).toEqual([100, 200, 100])
    expect(shareWidth(2, 300, [{ pt: 600 }])).toEqual([150, 150])
    // (never too narrow to hold a letter)
    expect(shareWidth(2, 300, [{ pt: 1 }, { pt: 999 }])).toEqual([18, 282])
    expect(shareWidth(3, 30, [{ pt: 1 }, { pt: 999 }])).toEqual([10, 10, 10])
    let s = 5
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    for (let i = 0; i < 2000; i++) {
      const n = 1 + rnd(12)
      const width = 50 + rnd(600)
      const w = shareWidth(n, width, Array.from({ length: rnd(14) }, () => [{}, { pt: rnd(900) }, { part: rnd(100) / 100 }][rnd(3)]))
      expect(w.length).toBe(n)
      expect(Math.abs(w.reduce((a, b) => a + b, 0) - width)).toBeLessThan(0.1)
      expect(Math.min(...w)).toBeGreaterThanOrEqual(Math.min(18, width / n) - 0.01)
    }
  })
})

test('cells pasted into a table keep the look of the cells they go into, their color on the text', async () => {
  const d = await pasted('<table><tr><td style="background-color:#ffff00">1</td><td>2</td></tr></table>', table([['a', 'b'], ['c', 'd']]) + para('end'), '0.1.0.0')
  expect(look(tableAt(d.blocks))).toEqual([[['', 'a'], ['', 'b']], [['', '1 (highlighted)'], ['', '2']]])
  d.close()
})

test('in a room both have the table, and the same file', async () => {
  const src = await bareDocx(para('one') + para('two'))
  const hub = new CollabHub()
  const all = await Promise.all(
    ['A', 'B'].map(async (name) => {
      const e = await load(src)
      registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
      return { ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => setTimeout(r, i < 10 ? 2 : 1))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev && !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  await quiet()
  const [a, b] = all
  a.ed.pasteRich(caret('1', 0), { files: [], getData: (t: string) => (t === 'text/html' ? ISSUE : '') } as unknown as DataTransfer)
  await quiet()
  expect(look(tableAt(b.blocks))).toEqual([[['#ffff00', '1. Check', '2. Sign'], ['#00ff00', '• Done']]])
  expect(tableAt(b.blocks).cols).toEqual(tableAt(a.blocks).cols)
  expect(await a.xml()).toBe(await b.xml())
  all.forEach((x) => (x.collab.close(), x.close()))
})

test('a row beside a cell from above reaches as far as its cells: a column for each, with a width', async () => {
  const c = (rowSpan = 1, colSpan = 1) => ({ blocks: [], rowSpan, colSpan })
  expect(columnsIn([[c(2), c()], [c(), c()]])).toBe(3)
  expect(columnsIn([[c(2), c()], [c(1, 2)]])).toBe(2)
  expect(columnsIn([])).toBe(1)
  expect(tableFromRows([[c(2), c()], [c(), c()]], 300, () => ({ t: 'p' }) as Paragraph).cols).toEqual([100, 100, 100])
  const d = await pasted('<table><tr><td rowspan="2">a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>')
  const xml = await d.xml()
  expect(xml.match(/<w:gridCol /g)!.length).toBe(3)
  expect(d.st.blocks.flatMap((b: any) => (b.t === 'tbl' ? b.rows.map((r: any) => r.cells.map((x: any) => x.blocks.map(textOf).join())) : []))).toEqual([['a', 'b', ''], ['c', 'd']])
  d.close()
})
