/** Inserted symbols (w:sym): the character a code of Symbol, Wingdings or Webdings is, wherever it is shown (#330) */
import { expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem } from '../src/core/draw/types'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { symbolChar, symbolShown } from '../src/core/symbol'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { docxBodyHtml, docxToText } from '../src/react/file/text'
import { bareDocx } from './docx-builder'
import { buildFont } from './font-tables'

const sym = (font: string | undefined, char: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:sym${font ? ` w:font="${font}"` : ''} w:char="${char}"/></w:r>`
const read = async (runs: string) => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(`<w:p>${runs}</w:p>`, { rPrDefault: '<w:rFonts w:ascii="Body" w:hAnsi="Body"/>' }))))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}
type Ref = Extract<Inline, { t: 'ref' }>
const family = (name: string, chars: string) => ({ family: name, src: buildFont({ family: name, advances: [1000, ...[...chars].map(() => 1000)], chars: [...chars].map((c, i) => [c.codePointAt(0)!, i + 1] as [number, number]) }) })
const pdfTexts = async (input: Awaited<ReturnType<typeof read>>, fonts: FontBook) => (await docxPages(input, { fonts, part: async () => null }))[0].items.filter((i): i is Extract<DrawItem, { t: 'text' }> => i.t === 'text')
const refs = async (runs: string) => ((await read(runs)).blocks[0] as Paragraph).runs as Ref[]

test('a symbol reads as the character it is, in the font of the text', async () => {
  const input = await read(sym('Wingdings', 'F0FE') + sym('Symbol', 'F061') + sym('Symbol', 'F0B3') + sym('Wingdings 2', 'F050') + sym('Wingdings 3', 'F067') + sym('Webdings', 'F061') + sym('wingdings', '46'))
  const runs = (input.blocks[0] as Paragraph).runs as Ref[]
  expect(runs.map((r) => r.text)).toEqual(['☑', 'α', '≥', '✓', '→', '✔', '☞'])
  expect(new Set(runs.map((r) => r.s.font))).toEqual(new Set([runs[0].s.font]))
  expect(runs[0].s.font).toMatch(/^"?Body/)
  // what is copied and downloaded
  expect(docxToText(input.blocks).trim()).toBe('☑α≥✓→✔☞')
  expect(docxBodyHtml(input.blocks)).toContain('α')
})

test('a picture with no counterpart is left to its font, and is no letter; other fonts are read as before', async () => {
  const [none, plain, bare, wide] = await refs(sym('Webdings', 'F04A') + sym('Times New Roman', 'F061') + sym(undefined, '263A') + sym('Symbol', '2192'))
  expect(none.text).toBe('\uf04a')
  expect(none.s.font).toMatch(/^"Webdings", /)
  expect([plain.text, bare.text, wide.text]).toEqual(['a', '☺', '→'])
  expect(plain.s.font).toMatch(/^"Times New Roman", /)
})

test('capitals do not change a symbol', async () => {
  const [a, b] = await refs(sym('Symbol', 'F061', '<w:caps/>') + sym('Symbol', 'F062', '<w:smallCaps/>'))
  expect([a.s.caps, b.s.smallCaps]).toEqual([false, false])
})

test('each code is one UTF-16 unit, a mapped one no space and no private character', () => {
  for (const f of ['Symbol', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings'])
    for (let c = 0x21; c < 0x100; c++) expect([f, c, /^[^\s\uE000-\uEFFF]$/.test(symbolChar(f, 0xf000 + c))]).toEqual([f, c, true])
  expect(symbolChar('Wingdings', 0xf061)).toBe('♋')
})

test('the space of each symbol font is a space, on screen and in a PDF: a line breaks at it', async () => {
  for (const f of ['Symbol', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings'])
    for (const code of ['F020', '20', '0020']) expect((await refs(sym(f, code)))[0]).toMatchObject({ text: ' ', s: { font: expect.stringContaining(`"${f}", `) } })
  expect(symbolShown('\uf020\uf0fc', 'Wingdings')).toBe(' ✓')
  const input = await read(`<w:r><w:t>${'a'.repeat(40)}</w:t></w:r>${sym('Wingdings', 'F020')}<w:r><w:t>${'b'.repeat(40)}</w:t></w:r>`)
  expect(docxToText(input.blocks).trim()).toBe(`${'a'.repeat(40)} ${'b'.repeat(40)}`)
  for (const fonts of [[family('Body', ' ab')], [family('Body', ' ab'), family('Wingdings', '\uf020')]]) {
    const texts = await pdfTexts(input, new FontBook(fonts))
    const [a, b] = ['a', 'b'].map((c) => texts.find((t) => t.text.includes(c))!)
    expect([b.y > a.y, b.x]).toEqual([true, a.x])
    expect(texts.some((t) => /[\uE000-\uF8FF]/.test(t.text))).toBe(false)
  }
})

test('text of an RTF file in Wingdings, read as Unicode, has the glyph of the font in a PDF that is given it', async () => {
  const client = await DocumentClient.open(new Blob([String.raw`{\rtf1\ansi{\fonttbl{\f0 Body;}{\f1\fcharset2 Wingdings;}}\f0 a\f1\u-4025?\u-3844?\f0 b\par}`]), { worker: false })
  const blocks: Block[] = []
  client.on('docx:blocks', (b) => blocks.push(...b))
  await client.call('docx.start')
  client.destroy()
  expect(docxToText(blocks).trim()).toBe('a☝✓b')
  const input = { ...(await read('')), blocks }
  const own = async (fonts: FontBook) => (await pdfTexts(input, fonts)).map((t) => t.text).join('')
  expect(await own(new FontBook([family('Body', ' ab'), family('Wingdings', '\uf047\uf0fc')]))).toBe('a\uf047\uf0fcb')
  expect(await own(new FontBook([family('Body', ' ab☝✓')]))).toBe('a☝✓b')
})

test('the PDF has the glyph of the symbol font when that is there, else the character in a font that has it', async () => {
  const input = await read(sym('Wingdings', 'F0FE') + sym('Symbol', 'F061'))
  const drawn = async (fonts: FontBook) => {
    return (await pdfTexts(input, fonts)).map((t) => [t.text, typeof t.font === 'object' && 'names' in t.font ? t.font.names.family : 'built-in'])
  }
  expect(await drawn(new FontBook([family('Body', ' abα')]))).toEqual([['☑', 'built-in'], ['α', 'Body']])
  expect(await drawn(new FontBook([family('Body', ' ab'), family('Other', '☑α')]))).toEqual([['☑', 'Other'], ['α', 'Other']])
  expect(await drawn(new FontBook([family('Body', ' abα'), family('Wingdings', '\uf0fe')]))).toEqual([['\uf0fe', 'Wingdings'], ['α', 'Body']])
})
