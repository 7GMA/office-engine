/** Delete over a table where a page break inside a paragraph stands beside the selection: the paragraph is written whole (#167) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const cut = (...texts: string[]) => `<w:p>${texts.map((t, i) => `${i ? '<w:r><w:br w:type="page"/></w:r>' : ''}${run(t)}`).join('')}</w:p>`
const SECT = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>own section</w:t></w:r></w:p>'
const T = table([['a', 'b']])
/** the blocks as text: `^` before what a page break puts on a new page, `§` the end of a section */
const shown = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + textOf(b) : b.t === 'tbl' ? '[table]' : '§'))
const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })

for (const [name, body, sel, want] of [
  ['from the part after a break', cut('First', 'Second') + T + para('Two') + para('End'), range('1', 3, '3', 2), ['First', '^Seco', 'End']],
  ['to the part before a break', para('One') + T + cut('First', 'Second') + para('End'), range('0', 2, '2', 3), ['Onst', '^Second', 'End']],
  ['both', cut('A', 'B', 'C') + T + para('x') + T + cut('D', 'E', 'F') + para('End'), range('1', 1, '7', 0), ['A', '^BE', '^F', 'End']],
  ['over another one a page break cuts', para('One') + T + cut('x', 'y') + T + cut('First', 'Second'), range('0', 2, '5', 3), ['Onst', '^Second']],
  ['over the end of a section', cut('A', 'B') + SECT + T + cut('C', 'D') + para('End'), range('1', 1, '5', 1), ['A', '^B', '^D', '§', 'End']],
  ['over two', cut('A', 'B') + SECT + SECT + cut('C', 'D') + para('End'), range('1', 0, '6', 0), ['A', '^C', '^D', '§', 'own section', '§', 'End']],
] as const)
  test(`${name}: deleted, saved, taken back and done again`, async () => {
    const d = await load(await bareDocx(body))
    const start = shown(d.blocks)
    const same = async (want: readonly string[]) => {
      await d.settle()
      expect(shown(d.blocks)).toEqual([...want])
      const again = await d.reopen()
      expect(shown(again.blocks)).toEqual([...want])
      again.close()
    }
    d.ed.input.lastSel = sel
    opDelete(d.ed, sel)
    const now = shown(d.blocks)
    // (what an emptied paragraph that holds a section break shows is the section's)
    await same(want.map((t) => (t === 'own section' ? '' : t)))
    d.ed.undo()
    await same(start)
    d.ed.redo()
    await same(now)
    d.close()
  })

test('typing over such a selection, and Backspace at the break afterwards', async () => {
  const d = await load(await bareDocx(cut('First', 'Second') + T + cut('Third', 'Fourth')))
  opInsert(d.ed, range('1', 3, '3', 2), 'X')
  await d.settle()
  expect(shown(d.blocks)).toEqual(['First', '^SecXird', '^Fourth'])
  opBackspace(d.ed, range('1', 0, '1', 0))
  await d.settle()
  expect(shown(d.blocks)).toEqual(['FirstSecXird', '^Fourth'])
  expect(new Set(d.blocks.map((b) => (b as Paragraph).pid)).size).toBe(1)
  const again = await d.reopen()
  expect(shown(again.blocks)).toEqual(['FirstSecXird', '^Fourth'])
  d.close(), again.close()
})

test('the bookmarks of the paragraph that is joined on stay in the file', async () => {
  const marked = cut('Third', 'Fourth').replace('<w:p>', '<w:p><w:bookmarkStart w:id="7" w:name="here"/>').replace('</w:p>', '<w:bookmarkEnd w:id="7"/></w:p>')
  const d = await load(await bareDocx(cut('First', 'Second') + T + marked + para('End')))
  opDelete(d.ed, range('1', 3, '3', 2))
  expect(await d.xml()).toContain('w:name="here"')
  d.close()
})

test('with changes tracked the text is struck out, and stays', async () => {
  const d = await load(await bareDocx(cut('First', 'Second') + T + cut('Third', 'Fourth')))
  d.ed.tracking = true
  opDelete(d.ed, range('1', 3, '3', 2))
  await d.settle()
  expect(shown(d.blocks)).toEqual(['First', '^Second', 'Third', '^Fourth'])
  expect([...(await d.xml()).matchAll(/<w:delText[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual(['ond', 'Th'])
  d.close()
})

test('in a room, over the end of a section: what the other person types in the other part stays', async () => {
  const { a, b, shows } = await docxRoom(cut('First', 'Second') + SECT + T + para('Third') + para('End'), shown)
  opDelete(a.ed, range('1', 3, '5', 2))
  opInsert(b.ed, range('0', 5, '0', 5), '!')
  expect(await shows()).toEqual(['First!', '^Secird', '§', 'End'])
})

test('in a room: the other person types in the rest of the paragraph meanwhile', async () => {
  const { a, b, shows } = await docxRoom(cut('First', 'Second') + T + cut('Third', 'Fourth') + para('End'), shown)
  opDelete(a.ed, range('1', 3, '3', 2))
  opInsert(b.ed, range('0', 5, '0', 5), '!')
  opInsert(b.ed, range('4', 6, '4', 6), '?')
  opInsert(b.ed, range('5', 3, '5', 3), '.')
  expect(await shows()).toEqual(['First!', '^Secird', '^Fourth?', 'End.'])
  a.ed.undo()
  await shows()
  a.ed.redo()
  await shows()
})
