/** Formats, Delete and typing over a selection of cells, or of text and cells (#215) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

const T = table([['a1', 'b1', 'c1'], ['a2', 'b2', 'c2']])
const body = para('top') + T + para('mid') + table([['d1', 'e1'], ['d2', 'e2']]) + para('bottom')
const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })
const all = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => all(c.blocks))) : []))
/** the text that is bold, one paragraph after the other */
const bold = (blocks: Block[]) => all(blocks).map((p) => p.runs.map((r) => (r.t === 'text' && r.s.b ? r.text : '')).join('')).filter(Boolean)
const shown = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map((x) => (x.t === 'p' ? textOf(x) : '#')).join('/')).join('|')) : '§'))
const open = async (b = body) => load(await bareDocx(b))
const T2 = [['a1|b1|c1', 'a2|b2|c2'], ['d1|e1', 'd2|e2']]

const cases = [
  ['cells of a table', range('1.0.1.0', 1, '1.1.2.0', 1), ['b1', 'c1', 'b2', 'c2'], ['top', ['a1||', 'a2||'], 'mid', T2[1], 'bottom'], '1.0.1.0'],
  ['the same from the last to the first', range('1.1.2.0', 1, '1.0.1.0', 1), ['b1', 'c1', 'b2', 'c2'], ['top', ['a1||', 'a2||'], 'mid', T2[1], 'bottom'], '1.0.1.0'],
  ['from the one below to the right to the one above to the left', range('1.0.2.0', 0, '1.1.1.0', 0), ['b1', 'c1', 'b2', 'c2'], ['top', ['a1||', 'a2||'], 'mid', T2[1], 'bottom'], '1.0.1.0'],
  ['over a table', range('0', 1, '2', 1), ['op', 'a1', 'b1', 'c1', 'a2', 'b2', 'c2', 'm'], ['tid', T2[1], 'bottom'], '0'],
  ['into a table', range('0', 1, '1.0.1.0', 1), ['op', 'a1', 'b1'], ['t', ['||c1', 'a2|b2|c2'], 'mid', T2[1], 'bottom'], '0'],
  ['out of a table', range('1.1.1.0', 1, '2', 1), ['b2', 'c2', 'm'], ['top', ['a1|b1|c1', 'a2||'], 'id', T2[1], 'bottom'], '1.1.1.0'],
  ['from a table into the next', range('1.1.2.0', 1, '3.0.0.0', 1), ['c2', 'mid', 'd1'], ['top', ['a1|b1|c1', 'a2|b2|'], '', ['|e1', 'd2|e2'], 'bottom'], '1.1.2.0'],
  ['over one table into the next', range('0', 0, '3.0.0.0', 1), ['top', 'a1', 'b1', 'c1', 'a2', 'b2', 'c2', 'mid', 'd1'], ['', ['|e1', 'd2|e2'], 'bottom'], '0'],
] as const

for (const [name, sel, look, left, at] of cases) {
  test(`${name}: Bold goes to all of it, is off with the next press, and is saved`, async () => {
    const d = await open()
    d.ed.input.lastSel = sel
    expect(d.ed.state(sel)?.b).toBe(false)
    d.ed.toggle('b')
    await d.settle()
    expect(bold(d.blocks)).toEqual([...look])
    expect(d.ed.state(sel)?.b).toBe(true)
    const again = await d.reopen()
    expect(bold(again.blocks)).toEqual([...look])
    again.close()
    d.ed.toggle('b')
    await d.settle()
    expect(bold(d.blocks)).toEqual([])
    d.ed.undo()
    expect(bold(d.blocks)).toEqual([...look])
    d.ed.undo()
    expect(bold(d.blocks)).toEqual([])
    expect(d.ed.canUndo).toBe(false)
    d.close()
  })

  test(`${name}: Delete, one step of Undo`, async () => {
    const d = await open()
    const was = shown(d.blocks)
    opDelete(d.ed, sel)
    await d.settle()
    expect(shown(d.blocks)).toEqual(left as never)
    const again = await d.reopen()
    expect(shown(again.blocks)).toEqual(left as never)
    again.close()
    d.ed.undo()
    await d.settle()
    expect(shown(d.blocks)).toEqual(was)
    expect(d.ed.canUndo).toBe(false)
    d.ed.redo()
    await d.settle()
    expect(shown(d.blocks)).toEqual(left as never)
    d.close()
  })

  test(`${name}: what is typed stands where it began`, async () => {
    const d = await open()
    opInsert(d.ed, sel, 'X')
    await d.settle()
    const o = at === '0' ? sel.a.o : 0
    expect(textOf(d.ed.para(at)!)[o]).toBe('X')
    expect(JSON.stringify(shown(d.blocks)).replace('X', '')).toBe(JSON.stringify(left))
    d.close()
  })
}

test('a paragraph command goes to the same: alignment, a style, a list and back, an indent', async () => {
  const d = await open()
  const sel = range('0', 1, '1.0.1.0', 0)
  const of = (get: (p: Paragraph) => unknown) => all(d.blocks).filter((p) => get(p)).map(textOf)
  d.ed.input.lastSel = sel
  d.ed.setPara({ align: 'center' }, { align: 'center' })
  await d.settle()
  expect(of((p) => p.ps.align === 'center')).toEqual(['top', 'a1', 'b1'])
  d.ed.toggleList('bullet')
  await d.settle()
  expect(of((p) => p.lst)).toEqual(['top', 'a1', 'b1'])
  d.ed.toggleList('bullet')
  await d.settle()
  expect(of((p) => p.lst)).toEqual([])
  d.ed.indent(1)
  await d.settle()
  expect(of((p) => p.ps.indL)).toEqual(['top', 'a1', 'b1'])
  d.close()
})

test('a table right beside the one the selection begins in, and one right before its end, go with the text between', async () => {
  const one = (t: string) => table([[t]])
  const d = await open(table([['a', 'b']]) + one('x') + para('m') + para('n') + one('y') + table([['c', 'd']]) + para('z'))
  opInsert(d.ed, range('0.0.1.0', 0, '5.0.0.0', 1), 'X')
  await d.settle()
  expect(shown(d.blocks)).toEqual([['a|X'], '', ['|d'], 'z'])
  d.ed.undo(), d.ed.undo()
  expect(shown(d.blocks)).toEqual([['a|b'], ['x'], 'm', 'n', ['y'], ['c|d'], 'z'])
  // no text at all between them
  opDelete(d.ed, range('0.0.1.0', 0, '1.0.0.0', 1))
  await d.settle()
  expect(shown(d.blocks).slice(0, 3)).toEqual([['a|'], [''], 'm'])
  d.close()
})

test('empty cells take the command too; empty cells deleted are no step to undo', async () => {
  const d = await open(table([['', ''], ['', '']]) + para('x'))
  const sel = range('0.0.0.0', 0, '0.1.1.0', 0)
  opDelete(d.ed, sel)
  expect(d.ed.canUndo).toBe(false)
  d.ed.input.lastSel = sel
  d.ed.setPara({ align: 'center' }, { align: 'center' })
  await d.settle()
  expect(all(d.blocks).map((p) => p.ps.align ?? '')).toEqual(['center', 'center', 'center', 'center', ''])
  opEnter(d.ed, sel)
  await d.settle()
  expect(shown(d.blocks)).toEqual([['/|', '|'], 'x'])
  d.close()
})

test('a merged cell, and one with a table and several paragraphs in it', async () => {
  const cell = (inner: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`
  const t = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(para('wide'), '<w:gridSpan w:val="2"/>')}</w:tr><w:tr>${cell(para('one') + para('two'))}${cell(table([['in']]) + para('after'))}</w:tr></w:tbl>`
  const d = await open(t + para('x'))
  const sel = range('0.0.0.0', 0, '0.1.0.0', 0)
  d.ed.input.lastSel = sel
  d.ed.toggle('b')
  expect(bold(d.blocks)).toEqual(['wide', 'one', 'two', 'after'])
  opDelete(d.ed, sel)
  await d.settle()
  expect(shown(d.blocks)).toEqual([['', '|'], 'x'])
  const again = await d.reopen()
  expect((again.blocks[0] as Table).rows[0].cells[0].colSpan).toBe(2)
  d.close(), again.close()
})

test('with changes tracked the text of the cells is struck out', async () => {
  const d = await open()
  d.ed.tracking = true
  opDelete(d.ed, range('0', 1, '1.0.1.0', 0))
  await d.settle()
  expect([...(await d.xml()).matchAll(/<w:delText[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual(['op', 'a1', 'b1'])
  d.close()
})

test('in a room: what another person types beside it, or in a cell of it, stays', async () => {
  const { a, b, shows } = await docxRoom(body, shown)
  opDelete(a.ed, range('1.0.0.0', 0, '1.1.1.0', 0))
  opInsert(b.ed, range('1.0.2.0', 2, '1.0.2.0', 2), '!')
  opInsert(b.ed, range('1.1.1.0', 2, '1.1.1.0', 2), '?')
  expect(await shows()).toEqual(['top', ['||c1!', '|?|c2'], 'mid', T2[1], 'bottom'])
  a.ed.input.lastSel = range('0', 0, '3.0.0.0', 0)
  a.ed.toggle('b')
  opInsert(b.ed, range('2', 1, '2', 1), 'i')
  await shows()
  expect(bold(b.blocks)).toEqual(['top', 'c1!', '?', 'c2', 'mid', 'd1'])
  a.ed.undo()
  await shows()
  // (one that someone wrote in since keeps the look, as any paragraph does)
  expect(bold(b.blocks)).toEqual(['mid'])
})
