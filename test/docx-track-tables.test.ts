/**
 * With Track changes on, what is done to the rows, columns and tables of a document, and to a selection that goes over a
 * table, is a tracked change: nothing leaves, the file says it, Reject all gives the original back (#667).
 */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { docxToText } from '../src/react/file/text'
import { opBackspace, opDelete, opInsert } from '../src/react/edit/input'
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

  test('a row with a table in a cell stays whole', async () => {
    const d = await open(para('a') + table(1, row([cell(table(1, row(['in'])) + para('under'))]), row(['z1'])) + para('z'))
    at(d, '1.0.0.1')
    d.ed.tableOp('delRow')
    const xml = await d.xml()
    expect(problems(xml)).toEqual([])
    expect(xml).toContain('>in</w:t>')
    const [back, gone] = [await decided(d, false), await decided(d, true)]
    expect(gone).toEqual(['a', ['z1'], 'z'])
    expect(JSON.stringify(back)).toContain('under')
    expect(JSON.stringify(back)).toContain('in')
    d.close()
  })

  test('a table inserted, and one pasted in the middle of a paragraph', async () => {
    const d = await open(para('one two') + para('z'))
    d.ed.input.sel = () => d.ed.input.lastSel
    at(d, '0', 3)
    ;(d.ed as any).pasteRich(caret('0', 3), { files: [], getData: (t: string) => (t === 'text/html' ? '<p>x</p><table><tr><td>1</td><td>2</td></tr></table><p>y</p>' : '') })
    await Bun.sleep(20)
    await d.settle()
    expect(shown(d.blocks).filter(Array.isArray)).toEqual([['+1|2']])
    at(d, String(d.blocks.length - 1))
    d.ed.insertTable(2, 1)
    await d.settle()
    expect(shown(d.blocks).filter(Array.isArray)).toEqual([['+1|2'], ['+', '+']])
    const back = await decided(d, false)
    expect(back.filter(Boolean)).toEqual(['one two', 'z'])
    d.close()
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
    expect(await decided(d, false)).toEqual(before)
    expect(await decided(d, true)).toEqual(['ond'])
    d.close()
  })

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
