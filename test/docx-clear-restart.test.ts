/** "Clear formatting" gives text the look of its style again, and a numbered item can be the first of its list again (#346) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph, RunStyle } from '../src/core/docx/types'
import { opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, listParts, para, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load, textOf } from './docx-table-harness'

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="36"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="Emphasis"><w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr></w:style>'
const LOUD = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:b/><w:i/><w:caps/><w:strike/><w:color w:val="FF0000"/><w:spacing w:val="40"/><w:sz w:val="40"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/>'
const run = (t: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (inner: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`
const open = async (body: string, parts: DocxParts = {}) => load(await bareDocx(body, { styles: STYLES, ...parts }))
const look = (q: Block, i = 0) => {
  const { font, sz, b, color, ...s } = ((q as Paragraph).runs[i] as { s: RunStyle }).s
  return [font?.split(',')[0].replace(/["']/g, ''), sz, !!b, color?.toLowerCase(), Object.entries(s).filter(([, v]) => v && v !== 'none').map(([k]) => k)]
}
const clear = async (d: Awaited<ReturnType<typeof open>>, a: string, ao: number, f: string, fo: number) => {
  d.ed.input.lastSel = { a: { pa: a, o: ao }, f: { pa: f, o: fo } }
  d.ed.clearFormat()
  await d.settle()
}

for (const [name, pPr, want] of [
  ['of the normal text', '', ['Georgia', 11, false, undefined, []]],
  ['of a heading', '<w:pStyle w:val="Heading1"/>', ['Georgia', 18, true, '#2f5496', []]],
] as const)
  test(`Clear formatting leaves what the style says, ${name}: in the file too, and one Undo gives it back`, async () => {
    const d = await open(p(run('loud', LOUD), pPr) + para('x'))
    const was = look(d.blocks[0])
    await clear(d, '0', 0, '0', 4)
    expect(look(d.blocks[0])).toEqual([...want] as never)
    expect((await d.xml()).match(/<w:r>.*?<\/w:r>/)![0]).toBe('<w:r><w:t xml:space="preserve">loud</w:t></w:r>')
    d.ed.undo()
    await d.settle()
    expect(look(d.blocks[0])).toEqual(was)
    d.close()
  })

test('Clear formatting takes a character style off; the language stays; a format set after it is written', async () => {
  const d = await open(p(run('soft', '<w:rStyle w:val="Emphasis"/><w:lang w:val="de-DE"/>') + run('gone', '<w:b/><w:vanish/>') + run('rest', '<w:b/>')))
  await clear(d, '0', 0, '0', 4)
  let xml = await d.xml()
  expect(xml).not.toContain('Emphasis')
  expect(xml).toContain('<w:rPr><w:lang w:val="de-DE"/></w:rPr>')
  // (what was not selected keeps its own)
  expect(xml).toContain('<w:rPr><w:b/><w:vanish/></w:rPr>')
  expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t[^>]*>rest/)
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 4 } }
  d.ed.setSize(30)
  await d.settle()
  xml = await d.xml()
  expect(xml).toMatch(/<w:lang w:val="de-DE"\/>.*soft/)
  expect(xml).toContain('<w:sz w:val="60"/>')
  d.close()
})

test('Clear formatting on a link: the font goes, it still looks like a link, and is one', async () => {
  const d = await open(p(run('plain')))
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 5 } }
  await d.ed.setLink('https://example.org')
  d.ed.setFont('Courier New')
  d.ed.toggle('b')
  await d.settle()
  await clear(d, '0', 0, '0', 5)
  expect(look(d.blocks[0])).toEqual(['Georgia', 11, false, '#0563c1', ['u']])
  expect(((d.blocks[0] as Paragraph).runs[0] as { href?: string }).href).toBe('https://example.org')
  const again = await d.reopen()
  expect(look(again.blocks[0])).toEqual(['Georgia', 11, false, '#0563c1', ['u']])
  d.close(), again.close()
})

const LIST = listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/>')
const item = (t: string, l = 0) => para(t, `<w:numPr><w:ilvl w:val="${l}"/><w:numId w:val="1"/></w:numPr>`)
const marks = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? `${b.marker?.text ?? '-'} ${textOf(b)}` : b.t))
const restart = async (d: Awaited<ReturnType<typeof open>>, pa: string) => {
  d.ed.input.lastSel = caret(pa)
  d.ed.restartList()
  await d.settle()
}

test('Restart at 1: the item is 1, those after it count on, also after an Enter and in the file saved; Undo takes it back', async () => {
  const d = await open(item('a') + item('b') + para('text') + item('c') + item('d'), LIST)
  await restart(d, '3')
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '- text', '1. c', '2. d'])
  opEnter(d.ed, caret('3', 1))
  await d.settle()
  opInsert(d.ed, caret('4', 0), 'new')
  await d.settle()
  const want = ['1. a', '2. b', '- text', '1. c', '2. new', '3. d']
  expect(marks(d.blocks)).toEqual(want)
  const again = await d.reopen()
  expect(marks(again.blocks)).toEqual(want)
  // (an item that is 1 has nothing to restart)
  expect([0, 2, 3, 4].map((i) => again.ed.restartable(caret(String(i))))).toEqual([undefined, undefined, undefined, '4'])
  again.close()
  for (let i = 0; i < 3; i++) d.ed.undo()
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '- text', '3. c', '4. d'])
  d.close()
})

test('Restart at 1 in a list made here, twice, and on a deeper level', async () => {
  const d = await open(['a', 'b', 'c', 'd', 'e'].map((t) => para(t)).join(''))
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '4', o: 1 } }
  d.ed.toggleList('number')
  await d.settle()
  await restart(d, '1')
  await restart(d, '3')
  expect(marks(d.blocks)).toEqual(['1. a', '1. b', '2. c', '1. d', '2. e'])
  const again = await d.reopen()
  expect(marks(again.blocks)).toEqual(['1. a', '1. b', '2. c', '1. d', '2. e'])
  // (a bulleted list made afterwards is one of its own)
  await restart(again, '4')
  again.ed.input.lastSel = caret('0')
  again.ed.toggleList('bullet')
  await again.settle()
  expect(marks(again.blocks)).toEqual(['• a', '1. b', '2. c', '1. d', '1. e'])
  d.close(), again.close()
  const deep = await open(item('a') + item('b', 1) + item('c', 1) + item('d'), LIST)
  await restart(deep, '2')
  expect(marks(deep.blocks)).toEqual(['1. a', 'a) b', 'a) c', '2. d'])
  deep.close()
})

test('in a room: both see the same, also when each restarts another item at once', async () => {
  const { a, b, shows } = await docxRoom(item('a') + item('b') + item('c') + item('d') + p(run('loud', LOUD)), (x) => [...marks(x), look(x[4])], { styles: STYLES, ...LIST })
  a.ed.input.lastSel = caret('1')
  a.ed.restartList()
  b.ed.input.lastSel = caret('3')
  b.ed.restartList()
  expect(((await shows()) as unknown[]).slice(0, 4)).toEqual(['1. a', '1. b', '2. c', '1. d'])
  b.ed.input.lastSel = { a: { pa: '4', o: 0 }, f: { pa: '4', o: 4 } }
  b.ed.clearFormat()
  expect(((await shows()) as unknown[])[5]).toEqual(['Georgia', 11, false, undefined, []])
})

test('Enter at the start of a table that opens the document puts a paragraph above it (as before)', async () => {
  const d = await open(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('cell')}</w:tc></w:tr></w:tbl>${para('x')}`)
  opEnter(d.ed, caret('0.0.0.0'))
  opInsert(d.ed, caret('0'), 'Title')
  await d.settle()
  expect(marks(d.blocks)).toEqual(['- Title', 'tbl', '- x'])
  d.close()
})
