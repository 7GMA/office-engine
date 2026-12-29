/**
 * With Track changes on, what is done to the rows, columns and tables of a document, and to a selection that goes over a
 * table, is a tracked change: nothing leaves, the file says it, Reject all gives the original back (#667).
 */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { shownIn } from '../src/core/docx/spec'
import { live } from '../src/react/docx/rows'
import { insertedTable } from '../src/react/docx/strike'
import { docxToText } from '../src/react/file/text'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para } from './docx-builder'
import { caret, load } from './docx-table-harness'
import { problems } from './docx-valid'

type Doc = Awaited<ReturnType<typeof load>>
const BY = 'w:author="Ann" w:date="2024-01-01T00:00:00Z"'
const cell = (x: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr>${x.startsWith('<') ? x : para(x)}</w:tc>`
const row = (cells: string[], pr = '') => `<w:tr>${pr ? `<w:trPr>${pr}</w:trPr>` : ''}${cells.map((c) => (c.startsWith('<w:tc>') ? c : cell(c))).join('')}</w:tr>`
const table = (cols: number, ...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`
const fees = para('Fees, VAT included.') + table(2, row(['Item', 'Price']), row(['North', '10'])) + para('Deposit is 30 percent.')

const open = async (body: string, author = 'Bob') => {
  const d = await load(await bareDocx(body))
  d.ed.author = () => author
  d.ed.setTracking(true)
  return d
}
/** the text of the blocks; a table: its rows, each with `+` or `-` before it, its cells too, where they are changes */
const sign = (tc: { k: string } | null | undefined) => (tc ? (tc.k === 'ins' ? '+' : '-') : '')
const shown = (blocks: Block[]): unknown[] =>
  blocks.map((b) =>
    b.t === 'tbl'
      ? b.rows.map((r) => sign(r.tc) + r.cells.map((c) => sign(c.tc) + shown(c.blocks).join('/')).join('|'))
      : b.t === 'p'
        ? b.runs.map((r) => (r.t !== 'text' ? (r.tc ? `[${sign(r.tc)}*]` : '*') : r.tc ? `[${sign(r.tc)}${r.text}]` : r.text)).join('') + (b.end ? `¶${sign(b.end)}` : '')
        : '',
  )
const file = async (d: Doc) => {
  const xml = await d.xml()
  expect(problems(xml)).toEqual([])
  const back = await load(await d.save())
  const out = shown(back.blocks)
  back.close()
  return out
}
/** all accepted, and all rejected, in the file opened again: what is left, no change among it */
const decided = async (d: Doc, accept: boolean) => {
  const back = await load(await d.save())
  expect((await back.ed.reviewAll(accept)).left).toBe(0)
  const xml = await back.xml()
  expect(problems(xml)).toEqual([])
  expect(xml).not.toMatch(/<w:(ins|del|cellIns|cellDel)[ >]/)
  const out = shown(back.blocks)
  back.close()
  return out
}
const at = (d: Doc, pa: string, o = 0) => (d.ed.input.lastSel = caret(pa, o))
const ORIGINAL = ['Fees, VAT included.', ['Item|Price', 'North|10'], 'Deposit is 30 percent.']

describe('the commands of the table menu', () => {
  const cases: [Parameters<Doc['ed']['tableOp']>[0], unknown, unknown][] = [
    ['delRow', ['Item|Price', '-[-North]|[-10]'], ['Item|Price']],
    ['delTable', ['-[-Item]|[-Price]', '-[-North]|[-10]'], undefined],
    ['rowBelow', ['Item|Price', 'North|10', '+|'], ['Item|Price', 'North|10', '|']],
    ['rowAbove', ['Item|Price', '+|', 'North|10'], ['Item|Price', '|', 'North|10']],
    ['delCol', ['-[-Item]|Price', '-[-North]|10'], ['Price', '10']],
    ['colLeft', ['+|Item|Price', '+|North|10'], ['|Item|Price', '|North|10']],
    ['colRight', ['Item|+|Price', 'North|+|10'], ['Item||Price', 'North||10']],
  ]
  for (const [op, marked, accepted] of cases)
    test(op, async () => {
      const d = await open(fees)
      at(d, '1.1.0.0')
      expect(d.ed.tableOp(op)).toBe(true)
      await d.settle()
      expect(shown(d.blocks)).toEqual([ORIGINAL[0], marked, ORIGINAL[2]])
      expect(await file(d)).toEqual([ORIGINAL[0], marked, ORIGINAL[2]])
      expect(await decided(d, false)).toEqual(ORIGINAL)
      expect(await decided(d, true)).toEqual([ORIGINAL[0], ...(accepted ? [accepted] : []), ORIGINAL[2]])
      d.ed.undo()
      expect(await file(d)).toEqual(ORIGINAL)
      d.ed.redo()
      expect(await file(d)).toEqual([ORIGINAL[0], marked, ORIGINAL[2]])
      d.close()
    })

  test('Delete row again and again goes on with the next one; the caret is where text can be typed', async () => {
    const d = await open(para('a') + table(1, row(['1']), row(['2']), row(['3'])) + para('z'))
    at(d, '1.0.0.0')
    const steps: string[] = []
    for (let i = 0; i < 3; i++) {
      d.ed.tableOp('delRow')
      await d.settle()
      steps.push(d.ed.pendingSel!.f.pa)
      d.ed.input.lastSel = d.ed.pendingSel!
    }
    expect(steps).toEqual(['1.1.0.0', '1.2.0.0', '1.2.0.0'])
    expect(shown(d.blocks)).toEqual(['a', ['-[-1]', '-[-2]', '-[-3]'], 'z'])
    // (once more: nothing left to delete)
    d.ed.tableOp('delRow')
    expect(await file(d)).toEqual(['a', ['-[-1]', '-[-2]', '-[-3]'], 'z'])
    expect(await decided(d, true)).toEqual(['a', 'z'])
    d.close()
  })

  test('what I put in goes for good when I delete it: a row, a column, a table; not with what somebody else wrote in it', async () => {
    const d = await open(fees)
    at(d, '1.1.0.0')
    d.ed.tableOp('rowBelow')
    opInsert(d.ed, caret('1.2.0.0'), 'mine')
    await d.settle()
    at(d, '1.2.0.0')
    d.ed.tableOp('delRow')
    expect(await file(d)).toEqual(ORIGINAL)
    at(d, '1.0.1.0')
    d.ed.tableOp('colRight')
    await d.settle()
    at(d, '1.0.2.0')
    d.ed.tableOp('delCol')
    expect(await file(d)).toEqual(ORIGINAL)
    at(d, '1.0.0.0')
    d.ed.tableOp('rowBelow')
    await d.settle()
    d.ed.author = () => 'Eve'
    opInsert(d.ed, caret('1.1.0.0'), 'hers')
    await d.settle()
    d.ed.author = () => 'Bob'
    at(d, '1.1.0.0')
    d.ed.tableOp('delRow')
    await d.settle()
    expect(shown(d.blocks)[1]).toEqual(['Item|Price', '-[-hers]|', 'North|10'])
    expect((d.blocks[1] as Table).rows[1].tc).toMatchObject({ k: 'del', author: 'Bob', ins: { k: 'ins', author: 'Bob' } })
    expect(await decided(d, false)).toEqual(ORIGINAL)
    expect(await decided(d, true)).toEqual(ORIGINAL)
    d.close()
  })

  test('my row at the end of a table whose other rows are all deleted goes', async () => {
    const d = await open(para('a') + table(1, row(['one'], `<w:del w:id="1" ${BY}/>`), row([''], '<w:ins w:id="2" w:author="Bob"/>')) + para('z'))
    at(d, '1.1.0.0')
    d.ed.tableOp('delRow')
    expect(await file(d)).toEqual(['a', ['-one'], 'z'])
    expect(d.ed.pendingSel).toEqual(caret('1.0.0.0'))
    d.close()
  })

  test('a row somebody else put in, or deleted already', async () => {
    const d = await open(para('a') + table(1, row(['put in'], `<w:ins w:id="1" ${BY}/>`), row([`<w:p><w:del w:id="2" ${BY}><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>`], `<w:del w:id="3" ${BY}/>`), row(['stays'])) + para('z'))
    at(d, '1.0.0.0')
    d.ed.tableOp('delRow')
    await d.settle()
    at(d, '1.1.0.0')
    d.ed.tableOp('delRow')
    await d.settle()
    const { rows } = d.blocks[1] as Table
    expect(rows[0].tc).toMatchObject({ k: 'del', author: 'Bob', ins: { author: 'Ann' } })
    expect(rows[1].tc).toMatchObject({ k: 'del', author: 'Ann' })
    expect((rows[1].cells[0].blocks[0] as Paragraph).runs[0].tc).toMatchObject({ author: 'Ann' })
    expect(await file(d)).toEqual(['a', ['-[-put in]', '-[-gone]', 'stays'], 'z'])
    expect(await decided(d, false)).toEqual(['a', ['gone', 'stays'], 'z'])
    expect(await decided(d, true)).toEqual(['a', ['stays'], 'z'])
    d.close()
  })

  const merged = table(3, row([cell('tall', '<w:vMerge w:val="restart"/>'), 'b1', 'c1']), row([cell('', '<w:vMerge/>'), 'b2', 'c2']), row([cell('wide', '<w:gridSpan w:val="2"/>'), 'c3']))
  test('merged cells: one goes with the last of its rows; a column under a wide one is refused and nothing is changed', async () => {
    const d = await open(para('a') + merged + para('z'))
    at(d, '1.0.1.0')
    d.ed.tableOp('delRow')
    expect(await file(d)).toEqual(['a', ['-tall|[-b1]|[-c1]', 'b2|c2', 'wide|c3'], 'z'])
    expect(await decided(d, true)).toEqual(['a', ['tall|b2|c2', 'wide|c3'], 'z'])
    at(d, '1.1.0.0')
    d.ed.tableOp('delRow')
    expect(await file(d)).toEqual(['a', ['-[-tall]|[-b1]|[-c1]', '-[-b2]|[-c2]', 'wide|c3'], 'z'])
    expect(await decided(d, true)).toEqual(['a', ['wide|c3'], 'z'])
    expect(await decided(d, false)).toEqual(['a', ['tall|b1|c1', 'b2|c2', 'wide|c3'], 'z'])
    const before = await d.xml()
    for (const op of ['delCol', 'colRight'] as const) {
      at(d, '1.0.0.0')
      expect(d.ed.tableOp(op)).toBe(false)
    }
    expect(await d.xml()).toBe(before)
    // (with tracking off it is done)
    d.ed.setTracking(false)
    expect(d.ed.tableOp('colRight')).toBe(true)
    d.close()
  })

  test('a row put in beside a column that is a change is part of it', async () => {
    const d = await open(fees)
    at(d, '1.0.0.0')
    d.ed.tableOp('delCol')
    await d.settle()
    at(d, '1.0.1.0')
    d.ed.tableOp('rowBelow')
    expect(await decided(d, true)).toEqual([ORIGINAL[0], ['Price', '', '10'], ORIGINAL[2]])
    expect(await decided(d, false)).toEqual(ORIGINAL)
    d.close()
  })

  test('a right-to-left table: the column at the left is put in after the one of the caret, and is a change', async () => {
    const d = await open(fees.replace('<w:tblPr/>', '<w:tblPr><w:bidiVisual/></w:tblPr>'))
    at(d, '1.0.1.0')
    d.ed.tableOp('colLeft')
    expect(await file(d)).toEqual([ORIGINAL[0], ['Item|Price|+', 'North|10|+'], ORIGINAL[2]])
    expect(await decided(d, false)).toEqual(ORIGINAL)
    d.close()
  })

  test('a row with a table in a cell stays whole', async () => {
    const d = await open(para('a') + table(1, row([cell(table(1, row(['in'])) + para('under'))]), row(['z1'])) + para('z'))
    const before = await d.xml()
    at(d, '1.0.0.1')
    d.ed.tableOp('delRow')
    const xml = await d.xml()
    expect(problems(xml)).toEqual([])
    // (the table in it is deleted too, in the file and as it is shown)
    expect(xml).toContain('>in</w:delText>')
    expect(xml.match(/<w:trPr><w:del /g)).toHaveLength(2)
    const { rows } = d.blocks[1] as Table
    const inner = shownIn(rows, 0, rows[0].cells[0])[0]
    expect(shown([inner])).toEqual([['-[-in]']])
    expect(shownIn(rows, 1, rows[1].cells[0])).toBe(rows[1].cells[0].blocks)
    expect(await decided(d, false)).toEqual(['a', ['in/under', 'z1'], 'z'])
    expect(await decided(d, true)).toEqual(['a', ['z1'], 'z'])
    d.ed.undo()
    expect(await d.xml()).toBe(before)
    d.close()
  })

  test('a table in a cell or row the file has as deleted stays as the file has it: all decided and undone, it is the same file', async () => {
    const [mark, inner] = [`w:id="9" ${BY}`, table(1, row(['in'])) + para('')]
    const d = await open(table(2, row(['a', cell(inner, `<w:cellDel ${mark}/>`)]), row([cell(inner), 'b'], `<w:del ${mark}/>`)) + para('z'))
    const was = await d.xml()
    for (const accept of [true, false]) {
      await d.ed.reviewAll(accept)
      await d.settle()
      expect(await d.xml()).not.toBe(was)
      d.ed.undo()
      await d.settle()
      expect(await d.xml()).toBe(was)
    }
    d.close()
  })

  test('a table in a merged cell goes with the last row of the cell; one deleted already stays as it is', async () => {
    const inner = table(1, row(['in']))
    const d = await open(para('a') + table(2, row([cell(inner + para('under'), '<w:vMerge w:val="restart"/>'), 'b1']), row([cell('', '<w:vMerge/>'), 'b2']), row(['c', 'b3'])) + para('z'))
    const nested = () => shown([shownIn((d.blocks[1] as Table).rows, 0, (d.blocks[1] as Table).rows[0].cells[0])[0]])
    at(d, '1.0.1.0')
    d.ed.tableOp('delRow')
    expect(await d.xml()).toContain('>in</w:t>')
    expect(nested()).toEqual([['in']])
    expect(await decided(d, true)).toEqual(['a', ['in/under|b2', 'c|b3'], 'z'])
    at(d, '1.1.0.0')
    d.ed.tableOp('delRow')
    const xml = await d.xml()
    expect(xml).toContain('>in</w:delText>')
    expect(nested()).toEqual([['-[-in]']])
    expect(await decided(d, true)).toEqual(['a', ['c|b3'], 'z'])
    expect(await decided(d, false)).toEqual(['a', ['in/under|b1', 'b2', 'c|b3'], 'z'])
    // (written again from that file: nothing is marked twice)
    const again = await d.reopen()
    again.ed.author = () => 'Eve'
    again.ed.setTracking(true)
    again.ed.input.lastSel = caret('1.2.0.0')
    again.ed.tableOp('delRow')
    const twice = await again.xml()
    expect(problems(twice)).toEqual([])
    const part = (x: string) => x.slice(x.indexOf('<w:tbl>', x.indexOf('<w:tbl>') + 1), x.indexOf('</w:tbl>')).replace(/w:id="\d+"/g, '')
    expect(part(twice)).toBe(part(xml))
    again.close()
    d.close()
  })

  test('the marks of paragraphs in a table put in are changes only where they can be decided', () => {
    const p: Paragraph = { t: 'p', ps: {}, runs: [{ t: 'text', text: 'x', s: {} }] }
    const t = { t: 'tbl', cols: [100], rows: [{ cells: [{ colSpan: 1, rowSpan: 1, blocks: [p, p] }] }] } as unknown as Table
    const ends = (on: boolean) => insertedTable(t, { k: 'ins' }, on).rows[0].cells[0].blocks.map((b) => !!(b as Paragraph).end)
    expect([ends(true), ends(false)]).toEqual([[true, false], [false, false]])
  })

  test('a table inserted, and one pasted in the middle of a paragraph', async () => {
    const d = await open(para('one two') + para('z'))
    d.ed.input.sel = () => d.ed.input.lastSel
    at(d, '0', 3)
    ;(d.ed as any).pasteRich(caret('0', 3), { files: [], getData: (t: string) => (t === 'text/html' ? '<p>x</p><table><tr><td>1</td><td>2</td></tr></table><p>y</p>' : '') })
    await Bun.sleep(20)
    await d.settle()
    expect(shown(d.blocks).filter(Array.isArray)).toEqual([['+[+1]|[+2]']])
    at(d, String(d.blocks.length - 1))
    d.ed.insertTable(2, 1)
    await d.settle()
    expect(shown(d.blocks).filter(Array.isArray)).toEqual([['+[+1]|[+2]'], ['+', '+']])
    expect(shown(d.blocks).slice(-3)).toEqual(['z¶+', ['+', '+'], ''])
    expect(await decided(d, false)).toEqual(['one two', 'z'])
    // (my own: a column, and a table, go for good)
    at(d, '1.0.0.0')
    const own = d.blocks.findIndex((b) => b.t === 'tbl')
    at(d, `${own}.0.0.0`)
    d.ed.tableOp('delCol')
    await d.settle()
    expect(shown(d.blocks)[own]).toEqual(['+[+2]'])
    d.ed.input.lastSel = caret(`${own}.0.0.0`)
    d.ed.tableOp('delTable')
    await d.settle()
    expect(shown(d.blocks).filter(Array.isArray)).toEqual([['+', '+']])
    d.close()
  })

  test('a table inserted before another one, after a page break, and in a paragraph that ends with a change: nothing stays when it is rejected', async () => {
    const broken = '<w:p><w:r><w:t>u</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>v</w:t></w:r></w:p>'
    for (const [body, pa, back] of [
      [para('one') + table(1, row(['x'])) + para('z'), '0', ['one', ['x'], 'z']],
      [broken + table(1, row(['x'])) + para('z'), '0', ['u', 'v', ['x'], 'z']],
      [para('one') + para('last'), '1', ['one', 'last']],
      [`<w:p><w:pPr><w:rPr><w:del w:id="1" ${BY}/></w:rPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>` + table(1, row(['x'])) + para('z'), '0', ['one', ['x'], 'z']],
    ] as const) {
      const d = await open(body)
      at(d, pa, 1)
      d.ed.insertTable(1, 1)
      expect(await decided(d, false)).toEqual([...back])
      expect((await decided(d, true)).filter((x) => JSON.stringify(x) === '[""]')).toHaveLength(1)
      d.ed.undo()
      expect((await file(d)).map((x) => (x === 'one¶-' ? 'one' : x))).toEqual([...back])
      d.close()
    }
  })

  test('paragraphs of a pasted cell are inserted ones, and somebody else\'s end of one in my row is not mine to take out', async () => {
    const d = await open(para('one') + para('z'))
    d.ed.input.sel = () => d.ed.input.lastSel
    ;(d.ed as any).pasteRich(caret('0', 3), { files: [], getData: (t: string) => (t === 'text/html' ? '<table><tr><td><p>p</p><p>q</p></td></tr></table>' : '') })
    await Bun.sleep(20)
    await d.settle()
    expect(shown(d.blocks)).toEqual(['one¶+', ['+[+p]¶+/[+q]'], '', 'z'])
    expect(await file(d)).toEqual(['one¶+', ['+[+p]¶+/[+q]'], '', 'z'])
    expect(await decided(d, false)).toEqual(['one', 'z'])
    d.ed.author = () => 'Eve'
    opEnter(d.ed, caret('1.0.0.1', 1))
    await d.settle()
    d.ed.author = () => 'Bob'
    at(d, '1.0.0.0')
    d.ed.tableOp('delRow')
    await d.settle()
    expect((d.blocks[1] as Table).rows[0].tc).toMatchObject({ k: 'del', author: 'Bob' })
    d.close()
  })

  test('a Markdown or HTML file, which has no tracked changes, is saved without what is deleted in a table', async () => {
    const cases = [['delRow', [['Item', 'Price'], ['South', '20']]], ['delCol', [['Price'], ['10'], ['20']]], ['delTable', undefined]] as const
    for (const [op, left] of cases) {
      const d = await load(new File(['one\n\n| Item | Price |\n| --- | --- |\n| North | 10 |\n| South | 20 |\n\nlast\n'], 'a.md', { type: 'text/markdown' }))
      d.ed.author = () => 'Bob'
      d.ed.setTracking(true)
      at(d, '1.1.0.0')
      d.ed.tableOp(op)
      await d.settle()
      const rows = live(d.blocks).flatMap((b) => (b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => shown(c.blocks).join('/'))) : []))
      expect(rows).toEqual((left ?? []).map((r) => [...r]))
      expect(live(d.blocks)).toHaveLength(left ? 3 : 2)
      expect(docxToText(d.blocks)).not.toContain(op === 'delCol' ? 'Item' : 'North')
      d.close()
    }
  })

  test('cells pasted into a table that is too small: the rows and columns it grows by', async () => {
    const d = await open(fees)
    d.ed.input.sel = () => d.ed.input.lastSel
    at(d, '1.1.1.0')
    ;(d.ed as any).pasteRich(caret('1.1.1.0'), { files: [], getData: (t: string) => (t === 'text/html' ? '<table><tr><td>1</td><td>2</td></tr><tr><td>3</td><td>4</td></tr></table>' : '') })
    await Bun.sleep(20)
    await d.settle()
    expect(shown(d.blocks)[1]).toEqual(['Item|Price|+', 'North|[-10][+1]|+[+2]', '+|[+3]|[+4]'])
    expect(await decided(d, false)).toEqual(ORIGINAL)
    expect(await decided(d, true)).toEqual([ORIGINAL[0], ['Item|Price|', 'North|1|2', '|3|4'], ORIGINAL[2]])
    // (as wide as it was)
    const back = await d.reopen()
    await back.ed.reviewAll(false)
    expect((back.blocks[1] as Table).cols.map(Math.round)).toEqual([100, 100])
    expect((await back.xml()).match(/<w:gridCol /g)).toHaveLength(2)
    back.close()
    d.close()
  })

  test('a row that merged cells cover whole is there again when a column put in is rejected, or goes', async () => {
    const vm = (t: string, k = '') => cell(t, `<w:vMerge${k}/>`)
    const start = ' w:val="restart"'
    const body = para('a') + table(2, row([vm('L', start), vm('R', start)]), row([vm(''), vm('')]), row(['b', 'c'])) + para('z')
    const d = await open(body)
    at(d, '1.2.0.0')
    d.ed.tableOp('colRight')
    await d.settle()
    expect(shown(d.blocks)[1]).toEqual(['L|+|R', '+', 'b|+|c'])
    expect(await decided(d, false)).toEqual(['a', ['L|R', '', 'b|c'], 'z'])
    at(d, '1.2.1.0')
    d.ed.tableOp('delCol')
    expect(await file(d)).toEqual(['a', ['L|R', '', 'b|c'], 'z'])
    d.close()
    // a cell of another row that goes leaves it as it is
    const one = await open(body.replace(cell('c'), cell('c', `<w:cellDel w:id="9" ${BY}/>`)))
    expect((await one.ed.reviewAll(true)).left).toBe(0)
    expect(shown(one.blocks)).toEqual(['a', ['L|R', '', 'b'], 'z'])
    one.close()
    // a row that begins after a column that goes
    const late = await open(para('a') + table(2, row([cell('x', `<w:cellDel w:id="9" ${BY}/>`), 'y']), row(['b'], '<w:gridBefore w:val="1"/>')) + para('z'))
    expect((late.blocks[1] as Table).rows[1].before).toBe(1)
    expect(live(late.blocks)[1]).toMatchObject({ cols: [expect.any(Number)], rows: [{}, { before: 0 }] })
    late.close()
  })

  test('a deleted column of merged cells: each part of one is marked in the file', async () => {
    const d = await open(para('a') + merged + para('z'))
    at(d, '1.0.0.0')
    d.ed.tableOp('delTable')
    d.ed.undo()
    // (the wide one is not in this one)
    const tall = table(2, row([cell('tall', '<w:vMerge w:val="restart"/>'), 'b1']), row([cell('', '<w:vMerge/>'), 'b2']), row(['c', 'b3']))
    const e = await open(para('a') + tall + para('z'))
    at(e, '1.0.0.0')
    e.ed.tableOp('delCol')
    expect((await e.xml()).match(/<w:cellDel /g)).toHaveLength(3)
    expect(await decided(e, true)).toEqual(['a', ['b1', 'b2', 'b3'], 'z'])
    // (a new row in the middle of the merged cell: its part of it is new, and marked as the cell is)
    at(e, '1.0.1.0')
    e.ed.setTracking(false)
    e.ed.tableOp('rowBelow')
    expect((await e.xml()).match(/<w:cellDel /g)).toHaveLength(4)
    expect(await decided(e, true)).toEqual(['a', ['b1', '', 'b2', 'b3'], 'z'])
    d.close()
    e.close()
  })

  test('a column deleted already is left as it is, one that is a change in part is refused', async () => {
    const put = cell('new', `<w:cellIns w:id="4" ${BY}/>`)
    const gone = (t: string) => cell(`<w:p><w:del w:id="5" ${BY}><w:r><w:delText>${t}</w:delText></w:r></w:del></w:p>`, `<w:cellDel w:id="6" ${BY}/>`)
    const d = await open(para('a') + table(3, row(['a1', put, gone('g1')]), row(['a2', 'b2', gone('g2')])) + para('z'))
    const before = await d.xml()
    at(d, '1.0.1.0')
    expect(d.ed.tableOp('delCol')).toBe(false)
    at(d, '1.0.2.0')
    expect(d.ed.tableOp('delCol')).toBe(true)
    expect(await d.xml()).toBe(before)
    // (a row put in beside them, and a cell split, are of no change of theirs)
    d.ed.setTracking(false)
    at(d, '1.0.0.0')
    d.ed.tableOp('rowAbove')
    await d.settle()
    expect(shown(d.blocks)[1]).toEqual(['||-', 'a1|+new|-[-g1]', 'a2|b2|-[-g2]'])
    d.close()
  })

  test('a split cell that was put in: the cells it gives are of no change', async () => {
    const d = await open(para('a') + table(2, row([cell('wide', `<w:gridSpan w:val="2"/><w:cellIns w:id="4" ${BY}/>`)]), row(['b', 'c'])) + para('z'))
    d.ed.input.sel = () => d.ed.input.lastSel
    d.ed.setTracking(false)
    at(d, '1.0.0.0')
    d.ed.unmergeCell()
    await d.settle()
    expect(shown(d.blocks)[1]).toEqual(['+wide|', 'b|c'])
    d.close()
  })

  test('the mark of a row stands where the schema has it: after the exceptions of its table, before the change of its format', async () => {
    const ex = '<w:tblPrEx><w:tblLayout w:type="fixed"/></w:tblPrEx>'
    const change = `<w:trPrChange w:id="8" ${BY}><w:trPr/></w:trPrChange>`
    const rows = row(['one']).replace('<w:tr>', `<w:tr>${ex}`) + row(['two'], `<w:cantSplit/>${change}`)
    const d = await open(para('a') + table(1, rows, row(['three'])) + para('z'))
    for (const pa of ['1.0.0.0', '1.1.0.0']) {
      at(d, pa)
      d.ed.tableOp('delRow')
      await d.settle()
    }
    const xml = await d.xml()
    expect(problems(xml)).toEqual([])
    expect(xml).toMatch(/<\/w:tblPrEx><w:trPr><w:del /)
    expect(xml).toMatch(/<w:cantSplit\/><w:del [^>]*\/><w:trPrChange /)
    d.close()
  })

  test('Delete table: the caret is in the paragraph after it; several paragraphs in a cell go with their marks', async () => {
    const d = await open(para('a') + table(1, row([cell(para('one') + para('two'))])) + para('z'))
    at(d, '1.0.0.1')
    d.ed.tableOp('delTable')
    expect(d.ed.pendingSel).toEqual(caret('2'))
    expect(await file(d)).toEqual(['a', ['-[-one]¶-/[-two]'], 'z'])
    expect(await decided(d, false)).toEqual(['a', ['one/two'], 'z'])
    expect(await decided(d, true)).toEqual(['a', 'z'])
    d.close()
  })
})

describe('a selection over a table', () => {
  const over = { a: { pa: '0', o: 6 }, f: { pa: '2', o: 10 } }
  const struck = ['Fees, [-VAT included.]¶-', ['-[-Item]|[-Price]', '-[-North]|[-10]'], '[-Deposit is] 30 percent.']

  test('Delete: all of it stays, marked; one step back; the caret where it began', async () => {
    const d = await open(fees)
    d.ed.input.lastSel = over
    opDelete(d.ed, over)
    await d.settle()
    expect(shown(d.blocks)).toEqual(struck)
    expect(d.ed.pendingSel).toEqual(caret('0', 6))
    expect(await file(d)).toEqual(struck)
    expect(await decided(d, false)).toEqual(ORIGINAL)
    expect(await decided(d, true)).toEqual(['Fees,  30 percent.'])
    // (as downloaded, the text reads accepted)
    expect(docxToText(d.blocks).trim()).toBe('Fees,  30 percent.')
    d.ed.undo()
    expect(await file(d)).toEqual(ORIGINAL)
    d.ed.redo()
    expect(await file(d)).toEqual(struck)
    // (once more over the same: nothing new)
    const n = d.ed.changeCount()
    opDelete(d.ed, over)
    await d.settle()
    expect(d.ed.changeCount()).toBe(n)
    d.close()
  })

  test('typed over, one line or several', async () => {
    for (const [text, accepted, rows] of [['!', ['Fees, ! 30 percent.'], 1], ['a\nb\nc', ['Fees, a', 'b', 'c 30 percent.'], 3]] as const) {
      const d = await open(fees)
      opInsert(d.ed, over, text)
      await d.settle()
      expect(shown(d.blocks)).toHaveLength(2 + rows)
      expect(await decided(d, false)).toEqual(ORIGINAL)
      expect(await decided(d, true)).toEqual([...accepted])
      d.close()
    }
  })

  test('with tracking off, several lines typed over it are there, and no more is deleted', async () => {
    const d = await open(fees + para('After'))
    d.ed.setTracking(false)
    opInsert(d.ed, over, 'a\nb')
    expect(await file(d)).toEqual(['Fees, a', 'b 30 percent.', 'After'])
    d.close()
  })

  test('over several tables, a page break and empty paragraphs; my own text in it goes', async () => {
    const body = para('one') + table(1, row(['t1'])) + para('') + para('mid') + table(1, row(['t2']), row(['t3'])) + `<w:p><w:r><w:t>two</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>three</w:t></w:r></w:p>` + para('end')
    const d = await open(body)
    const before = shown(d.blocks)
    opInsert(d.ed, caret('3', 3), ' MINE')
    await d.settle()
    const last = d.blocks.length - 1
    opDelete(d.ed, { a: { pa: '0', o: 1 }, f: { pa: String(last), o: 1 } })
    await d.settle()
    expect(JSON.stringify(shown(d.blocks))).not.toContain('MINE')
    expect(shown(d.blocks).slice(-3)).toEqual(['[-two]', '[-three]¶-', '[-e]nd'])
    expect(await decided(d, false)).toEqual(before)
    expect(await decided(d, true)).toEqual(['ond'])
    d.close()
  })

  test('a paragraph with a page break before a table is one with the others that are deleted', async () => {
    const broken = '<w:p><w:r><w:t>u</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>v</w:t></w:r></w:p>'
    const d = await open(para('aaa') + broken + table(1, row(['x'])) + para('zzz') + para('after'))
    const last = d.blocks.length - 2
    opDelete(d.ed, { a: { pa: '0', o: 2 }, f: { pa: String(last), o: 1 } })
    await d.settle()
    // (not the mark of the last one, which goes on)
    expect(shown(d.blocks).slice(-2)).toEqual(['[-z]zz', 'after'])
    expect(await decided(d, true)).toEqual(['aazz', 'after'])
    expect(await decided(d, false)).toEqual(['aaa', 'u', 'v', ['x'], 'zzz', 'after'])
    d.close()
  })

  test('all of a document that is only tables I put in: they go, a paragraph is left', async () => {
    const d = await open(table(2, row(['', ''], '<w:ins w:id="1" w:author="Bob"/>')))
    expect(d.blocks).toHaveLength(1)
    d.ed.input.sel = () => d.ed.input.lastSel
    const s = d.ed.all()!
    Object.assign(d.ed.input, { lastSel: s, whole: s })
    opDelete(d.ed, s)
    expect(shown(d.blocks)).toEqual([''])
    d.close()
  })

  test('all of a long document with many tables goes in time that grows as it does', async () => {
    let body = ''
    for (let i = 0; i < 2000; i++) body += para(`t${i}`) + para('') + table(1, row(['x']))
    const d = await open(body + para('z'))
    d.ed.input.sel = () => d.ed.input.lastSel
    const s = d.ed.all()!
    Object.assign(d.ed.input, { lastSel: s, whole: s })
    const t = performance.now()
    opDelete(d.ed, s)
    while (d.ed.busy) await new Promise<void>((r) => setImmediate(r))
    expect(performance.now() - t).toBeLessThan(4000)
    expect((d.blocks[2] as Table).rows[0].tc?.k).toBe('del')
    d.close()
  }, 30000)

  test('from a paragraph into a table, or out of one: as with tracking off, nothing goes', async () => {
    for (const sel of [{ a: { pa: '0', o: 6 }, f: { pa: '1.1.0.0', o: 2 } }, { a: { pa: '1.0.1.0', o: 1 }, f: { pa: '2', o: 3 } }]) {
      const d = await open(fees)
      opDelete(d.ed, sel)
      opBackspace(d.ed, sel)
      expect(await file(d)).toEqual(ORIGINAL)
      d.close()
    }
  })

  test('a field of which only a part is in it keeps its marks', async () => {
    const c = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`
    const field = (t: string) => `${c('begin')}<w:r><w:instrText> REF b </w:instrText></w:r>${c('separate')}<w:r><w:t>${t}</w:t></w:r>${c('end')}`
    const body = `<w:p><w:r><w:t>see </w:t></w:r>${field('first')}</w:p>` + table(1, row(['t'])) + `<w:p>${field('last')}<w:r><w:t> on</w:t></w:r></w:p>`
    const d = await open(body)
    const at = (i: number, word: string) => {
      let o = 0
      for (const r of (d.blocks[i] as Paragraph).runs) {
        if (r.t === 'text' && r.text === word) return o + 2
        o += r.t === 'text' ? r.text.length : 1
      }
      return -1
    }
    opDelete(d.ed, { a: { pa: '0', o: at(0, 'first') }, f: { pa: '2', o: at(2, 'last') } })
    await d.settle()
    for (const [accept, text] of [[true, 'see fist on'], [false, 'see firsttlast on']] as const) {
      const e = await load(await d.save())
      expect((await e.ed.reviewAll(accept)).left).toBe(0)
      const xml = await e.xml()
      expect(problems(xml)).toEqual([])
      expect([...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].map((m) => m[1]).join('')).toBe(text)
      for (const t of ['begin', 'separate', 'end']) expect(xml.split(`"${t}"`)).toHaveLength(3)
      e.close()
    }
    d.close()
  })

  test('the reference of a note, which is not seen, goes with the mark after it', async () => {
    const d = await open(`<w:p><w:r><w:t>see</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows="1" w:id="2"/><w:t>*</w:t></w:r></w:p>` + table(1, row(['t'])) + para('low'))
    expect((d.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['see', 'ref', '*'])
    opDelete(d.ed, { a: { pa: '0', o: 4 }, f: { pa: '2', o: 1 } })
    await d.settle()
    expect(shown(d.blocks)[0]).toBe('see[-*][-*]¶-')
    d.close()
  })

  test('pictures, fields, notes and equations in it are deleted as its text is, and come back', async () => {
    const field = '<w:fldSimple w:instr=" DATE "><w:r><w:t>1 May</w:t></w:r></w:fldSimple>'
    const math = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'
    const image = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill/><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const things = `<w:p><w:r><w:t>see </w:t></w:r>${field}<w:r><w:t> and </w:t></w:r>${math}${image}<w:hyperlink w:anchor="b"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r><w:r><w:tab/><w:t>t</w:t></w:r></w:p>`
    const d = await open(para('top') + things + table(1, row([cell(things)])) + para('low'))
    const plain = await d.xml()
    opDelete(d.ed, { a: { pa: '0', o: 1 }, f: { pa: '3', o: 1 } })
    await d.settle()
    const xml = await d.xml()
    expect(problems(xml)).toEqual([])
    for (const part of ['<w:drawing', 'oMath', 'DATE', 'F0FC']) expect(xml.split(part)).toHaveLength(plain.split(part).length)
    const back = await load(await d.save())
    await back.ed.reviewAll(false)
    const restored = await back.xml()
    for (const part of ['<w:drawing', 'oMath', 'DATE', 'F0FC', '>see', '>link<']) expect(restored.split(part)).toHaveLength(plain.split(part).length)
    back.close()
    expect(await decided(d, true)).toEqual(['tow'])
    d.close()
  })
})

test('a row that is a change has its moment in UTC beside the time of its author\'s clock, as text has', async () => {
  const time = 'w:id="9" w:author="Ann" w:date="2024-01-01T09:00:00Z" w16du:dateUtc="2024-01-01T07:00:00Z" xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"'
  const d = await open(para('a') + table(1, row(['one']), row(['two'], `<w:ins ${time}/>`)) + para('z'))
  at(d, '1.1.0.0')
  d.ed.tableOp('delRow')
  await d.settle()
  const { tc } = (d.blocks[1] as Table).rows[1]
  expect(tc?.ins?.utc).toBe('2024-01-01T07:00:00Z')
  expect(tc?.utc).toBeTruthy()
  const back = await load(await d.save())
  expect((back.blocks[1] as Table).rows[1].tc).toMatchObject({ k: 'del', date: tc!.date, utc: tc!.utc, ins: { date: '2024-01-01T09:00:00Z', utc: '2024-01-01T07:00:00Z' } })
  back.close()
  d.close()
})
