/** Characters that are not drawn: direction marks, joiners, variation selectors… in measured text and PDF files (#786) */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { layoutParagraphs, textLine } from '../src/core/draw/text'
import type { DrawItem } from '../src/core/draw/types'
import { Font, FontBook, layoutText, needsShaping, type Shaper } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { writePdf } from '../src/core/pdf/writer'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { buildFont, layoutTable, ligatureSubst, pairPos, type FontSpec } from './font-tables'

// glyph 0 the missing glyph, 1 the space, 2–27 a–z (500 wide), 28 the fi ligature, 29 é, 30 a check mark, then the
// signs Arial has for joiners and direction marks: a thin line, 100 wide
const LETTER = (c: string) => c.charCodeAt(0) - 0x61 + 2
const SIGNS = [0xad, 0x200b, 0x200c, 0x200d, 0x200e, 0x200f]
const chars: [number, number][] = [[0x20, 1], ...Array.from({ length: 26 }, (_, i) => [0x61 + i, 2 + i] as [number, number]), [0xe9, 29], ...SIGNS.map((cp, i) => [cp, 31 + i] as [number, number])]
const advances = [600, 250, ...Array<number>(26).fill(500), 700, 500, 900, ...SIGNS.map(() => 100)]
const TEXT: FontSpec = {
  advances,
  chars: chars.sort((a, b) => a[0] - b[0]),
  gsub: layoutTable(false, [['liga', [0]]], [{ type: 4, subtables: [ligatureSubst([[[LETTER('f'), LETTER('i')], 28]])] }]),
  gpos: layoutTable(true, [['kern', [0]]], [{ type: 2, subtables: [pairPos([[LETTER('a'), LETTER('v'), -80]])] }]),
}
/** a font of signs: the check mark, nothing for U+FE0F */
const CHECK: FontSpec = { advances: [600, 250, ...Array<number>(28).fill(0), 900], chars: [[0x20, 1], [0x2714, 30]] }
const open = (spec: FontSpec) => Font.open(buildFont(spec))
const book = () => new FontBook([{ family: 'Body', src: buildFont(TEXT) }, { family: 'Signs', src: buildFont(CHECK) }])
const cps = (a: number, b: number) => Array.from({ length: b - a + 1 }, (_, i) => a + i)
const HIDDEN = [0xad, 0x34f, 0x61c, 0x17b4, 0x17b5, ...cps(0x180b, 0x180f), ...cps(0x200b, 0x200f), ...cps(0x202a, 0x202e), ...cps(0x2060, 0x206f), ...cps(0xfe00, 0xfe0f), 0xfeff, 0xe0001, ...cps(0xe0020, 0xe007f), ...cps(0xe0100, 0xe01ef)]
const ch = String.fromCodePoint

describe('the glyphs of a text', () => {
  test('none of them is drawn, whatever sign the font has for it: a space of no width in its place', async () => {
    const font = await open(TEXT)
    for (const cp of HIDDEN) {
      const run = layoutText(font, `b${ch(cp)}c`)
      expect([cp.toString(16), run.glyphs, run.advances, run.clusters, run.missing]).toEqual([cp.toString(16), [LETTER('b'), 1, LETTER('c')], [500, 0, 500], [0, 1, cp > 0xffff ? 3 : 2], 0])
    }
    // first, last, many, and alone
    expect(layoutText(font, '\ufeffab\u200e\u200f').glyphs).toEqual([1, LETTER('a'), LETTER('b'), 1, 1])
    expect(layoutText(font, '\u200e').width).toBe(0)
    // (no space in the font: no glyph, and no missing one)
    const bare = await open({ advances: [600, 500], chars: [[0x62, 1]] })
    expect(layoutText(bare, 'b\u200eb\ufe0f')).toMatchObject({ glyphs: [1, 1], clusters: [0, 2], missing: 0 })
  })

  test('their neighbours: spaces and other characters a font lacks are what they were', async () => {
    const font = await open(TEXT)
    for (const cp of [0x115f, 0x1160, 0x3164, 0xffa0, 0x200a, 0x2010, 0x2028, 0x2029, 0x202f, 0x205f, 0x2070, 0xfdff, 0xfe10, 0xfffd]) expect([cp, layoutText(font, `b${ch(cp)}`).missing]).toEqual([cp, 1])
  })

  test('what is around them kerns and joins as if they were not there; a non-joiner keeps a ligature apart', async () => {
    const font = await open(TEXT)
    for (const mark of ['', '\u200e', '\u2060', '\ufe0f', '\u200c', '\u200d']) expect([mark, layoutText(font, `a${mark}v`).width]).toEqual([mark, 920])
    expect(layoutText(font, 'f\u200di')).toMatchObject({ glyphs: [28, 1], clusters: [0, 1] })
    expect(layoutText(font, 'f\u200ci')).toMatchObject({ glyphs: [LETTER('f'), 1, LETTER('i')], advances: [500, 0, 500], clusters: [0, 1, 2] })
    expect(layoutText(font, 'f\u200e\u200c\u200ei fi')).toMatchObject({ glyphs: [LETTER('f'), 1, 1, 1, LETTER('i'), 1, 28], clusters: [0, 1, 2, 3, 4, 5, 6] })
  })

  test('an emoji sequence: a ligature of the font that has the joiner, the selector or the tags among its parts', async () => {
    // 1 man, 2 woman, 3 heart, 4 black flag, 5 joiner, 6 U+FE0F, 7–8 tags g and b, 9 cancel tag; 10 couple, 11 couple with heart, 12 flag, 13 joiner and heart
    const EMOJI: FontSpec = {
      cmap12: true,
      advances: [600, 1000, 1000, 1000, 1000, 10, 20, 30, 30, 30, 1200, 1300, 1400, 700],
      chars: [[0x200d, 5], [0x2764, 3], [0xfe0f, 6], [0x1f3f4, 4], [0x1f468, 1], [0x1f469, 2], [0xe0062, 8], [0xe0067, 7], [0xe007f, 9]],
      gsub: layoutTable(false, [['ccmp', [0]]], [{ type: 4, subtables: [ligatureSubst([[[1, 5, 3, 6, 5, 2], 11], [[1, 5, 2], 10], [[4, 7, 8, 9], 12]])] }]),
    }
    const font = await open(EMOJI)
    const [man, woman, flag] = [ch(0x1f468), ch(0x1f469), ch(0x1f3f4)]
    const laid = (text: string, opts = {}) => {
      const r = layoutText(font, text, opts)
      return [r.glyphs.join(' '), r.width, r.clusters.join(' '), r.missing]
    }
    expect(laid(`${man}\u200d${woman}`)).toEqual(['10', 1200, '0', 0])
    expect(laid(`${man}\u200d${woman}${man}`)).toEqual(['10 1', 2200, '0 5', 0])
    expect(laid(`${man}\u200d\u2764\ufe0f\u200d${woman}`)).toEqual(['11', 1300, '0', 0])
    expect(laid(`${flag}${ch(0xe0067)}${ch(0xe0062)}${ch(0xe007f)}`)).toEqual(['12', 1400, '0', 0])
    // letter spacing turns off the ligatures of letters, not these
    expect(laid(`${man}\u200d${woman}`, { letterSpacing: 10 })).toEqual(['10', 1210, '0', 0])
    // one that is not among the parts is gone over, and still in its place
    expect(layoutText(await open({ ...EMOJI, chars: [[0x20, 13], ...EMOJI.chars] }), `${man}\ufe0f\u200d${woman}`)).toMatchObject({ glyphs: [10, 13], advances: [1200, 0], clusters: [0, 2] })
    // sequences the font has no ligature for: the parts, nothing for what joins them
    expect(laid(`${woman}\u200d${man}`)).toEqual(['2 1', 2000, '0 3', 0])
    expect(laid(`${flag}${ch(0xe0067)}${ch(0xe007f)}`)).toEqual(['4', 1000, '0', 0])
    expect(laid(`${man}\u200c${woman}`)).toEqual(['1 2', 2000, '0 3', 0])
    // in a PDF: one glyph, the whole sequence as its text
    const text = `x${man}\u200d${woman}`
    const { pages, text: items } = await drawn(text, new FontBook([{ family: 'Body', src: buildFont({ ...TEXT }) }, { family: 'Body', src: buildFont(EMOJI) }]))
    expect(items.flatMap((t) => t.glyphs)).toEqual([LETTER('x'), 10])
    expect(await inflated(await writePdf(pages, {}))).toMatch(/<d83ddc68200dd83ddc69>/i)
  })

  test('a letter and its accent compose with a variation selector after them', async () => {
    expect(layoutText(await open(TEXT), 'e\u0301\ufe0f')).toMatchObject({ glyphs: [29, 1], clusters: [0, 2], missing: 0 })
  })

  test('direction marks need no shaping, joiners do; letter spacing passes them over, from a shaper too', async () => {
    const font = await open(TEXT)
    expect(['a\u200e', 'a\u202a\u202c', 'a\u2066\u2069', 'a\u200d', 'a\ufe0f'].map(needsShaping)).toEqual([false, false, false, true, true])
    expect(layoutText(font, 'ab\u200e\u200f').exact).toBe(true)
    expect(layoutText(font, 'a\u200eb', { letterSpacing: 10 }).width).toBe(1020)
    const shaper: Shaper = { shape: (_f, text) => [...text].map((c, i) => ({ glyph: c === '\u200d' ? 1 : LETTER(c), advance: c === '\u200d' ? 0 : 500, dx: 0, dy: 0, cluster: i })) }
    expect(layoutText(font, 'a\u200db', { letterSpacing: 10, shaper }).width).toBe(1020)
  })

  test('a long text of them takes no longer than one of letters', async () => {
    const font = await open(TEXT)
    const n = 200_000
    const at = performance.now()
    expect(layoutText(font, 'a\u200e'.repeat(n)).glyphs.length).toBe(2 * n)
    // (each put in by moving all behind it: minutes)
    expect(performance.now() - at).toBeLessThan(5000)
  })
})

describe('the font of each character', () => {
  const pieces = async (text: string) => {
    const m = await book().measure({ text, font: 'Body, Signs', size: 10 })
    return [m.pieces.map((p) => [text.slice(p.from, p.to), p.family]), m.unsure.includes('missing'), m.width]
  }
  test('they stay with the text before them, or go with the first text', async () => {
    expect(await pieces('\u2714\ufe0f ok')).toEqual([[['\u2714\ufe0f', 'signs'], [' ok', 'body']], false, 21.5])
    // (the text font has a sign for a direction mark: no reason to go to it)
    expect(await pieces('\u2714\u200e\u2714')).toEqual([[['\u2714\u200e\u2714', 'signs']], false, 18])
    expect(await pieces('\ufeff\u200e\u2714')).toEqual([[['\ufeff\u200e\u2714', 'signs']], false, 9])
    expect(await pieces('\u200f\ufe0f')).toEqual([[['\u200f\ufe0f', 'body']], false, 0])
    expect(await pieces('')).toEqual([[], false, 0])
  })
})

/** the text commands of a document's first page */
async function drawn(body: string, fonts: FontBook, rPr = '<w:rFonts w:ascii="Body" w:hAnsi="Body"/>', pPr = '') {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(`<w:p>${pPr}<w:r><w:t xml:space="preserve">${body}</w:t></w:r></w:p>`, { rPrDefault: `${rPr}<w:sz w:val="20"/>` }))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages = await docxPages(await readDocx(doc), { fonts, part: async () => null, onWarning: () => {} })
  const text = (items: DrawItem[]): Extract<DrawItem, { t: 'text' }>[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? text(i.items) : []))
  return { pages, text: text(pages[0].items) }
}
const sum = (a: number[]) => a.reduce((x, y) => x + y, 0)
/** the streams of a PDF inflated and joined */
async function inflated(pdf: Uint8Array): Promise<string> {
  const s = Array.from(pdf, (b) => String.fromCharCode(b)).join('')
  let out = ''
  for (const m of s.matchAll(/stream\r?\n([\s\S]*?)\r?\nendstream/g)) {
    try {
      out += await new Response(new Blob([Uint8Array.from(m[1], (c) => c.charCodeAt(0))]).stream().pipeThrough(new DecompressionStream('deflate'))).text()
    } catch {}
  }
  return out
}

describe('PDF files', () => {
  const MIX = 'b\u200ec\u200f d\u200de\u200cf \ufe0fg\u00adh\u202ax\u202c'
  const plain = MIX.replace(/[^a-z ]/g, '')

  test('a document set in a font file, and in Helvetica when none is given: as wide as without them, no ? and no hyphen', async () => {
    for (const fonts of [book(), new FontBook([])]) {
      const a = (await drawn(MIX, fonts)).text
      const b = (await drawn(plain, fonts)).text
      // (the reader leaves a soft hyphen out)
      expect(a.map((t) => t.text).join('')).toBe(MIX.replace('\u00ad', ''))
      expect(sum(a.flatMap((t) => t.advances))).toBeCloseTo(sum(b.flatMap((t) => t.advances)), 5)
      const seen = (list: typeof a) => list.flatMap((t) => t.glyphs.filter((_, i) => t.advances[i] > 0))
      expect(seen(a)).toEqual(seen(b))
      for (const t of a) for (const [i, g] of t.glyphs.entries()) if (!t.advances[i]) expect(g).toBe(typeof t.font === 'string' ? 0x20 : 1)
    }
  })

  test('character spacing passes them over', async () => {
    for (const fonts of [book(), new FontBook([])]) {
      const width = async (s: string) => sum((await drawn(s, fonts, '<w:rFonts w:ascii="Body" w:hAnsi="Body"/><w:spacing w:val="40"/>')).text.flatMap((t) => t.advances))
      expect(await width('a\u200eb\ufe0fc')).toBeCloseTo(await width('abc'), 5)
      // (the text of slides, sheets and pictures)
      const line = async (text: string) => (await textLine(fonts, text, { font: 'Body', size: 10, color: { r: 0, g: 0, b: 0, a: 1 }, spacing: 3 })).width
      expect(await line('a\u200eb\ufe0fc')).toBeCloseTo(await line('abc'), 5)
    }
  })

  test('one after the spaces a full line ends with starts no line of its own', async () => {
    const color = { r: 0, g: 0, b: 0, a: 1 }
    // a box as wide as the word and the space, and one as wide as the word: 5 for a letter, 2.5 for a space
    for (const wide of [22.5, 20]) {
      const lines = async (text: string) => {
        const { items } = await layoutParagraphs(book(), [{ runs: [{ text, style: { font: 'Body', size: 10, color } }], align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 10 }], wide)
        return new Set(items.flatMap((i) => (i.t === 'text' ? [i.y] : []))).size
      }
      expect([wide, await lines('aaaa \u200f'), await lines('aaaa  \u200f\u200e '), await lines('aaaa \u200faaaa')]).toEqual([wide, 1, 1, 2])
    }
    // in a document: 468 points between the margins are 93 letters and a space
    const a = 'a'.repeat(93)
    for (const jc of ['left', 'both']) {
      const lines = async (text: string) => new Set((await drawn(text, book(), undefined, `<w:pPr><w:jc w:val="${jc}"/></w:pPr>`)).text.map((t) => t.y)).size
      expect([jc, await lines(`${a} \u200f`), await lines(`${a}  \u200f `), await lines(`${a} \u200fb`)]).toEqual([jc, 1, 1, 2])
    }
  })

  test('the text copied from the file has them, and spaces stay spaces', async () => {
    const { pages } = await drawn('a\u200eb c d', book())
    const out = await inflated(await writePdf(pages, {}))
    // the space's glyph stands for a space, no glyph for the mark: only the text with it is given apart
    expect(out).toMatch(/<[0-9a-f]{4}> <0020>/i)
    expect(out).not.toMatch(/<200e>/i)
    expect(out.match(/\/ActualText/g)?.length).toBe(1)
    const none = await inflated(await writePdf((await drawn('a b c d', book())).pages, {}))
    expect(none).not.toContain('/ActualText')
  })

  test('a font that may not be embedded: Helvetica in its place, without a ? for them', async () => {
    const fonts = new FontBook([{ family: 'Body', src: buildFont({ ...TEXT, fsType: 2 }) }])
    const { pages, text } = await drawn('a\u200eb\ufe0fc', fonts)
    expect(typeof text[0].font).toBe('object')
    const out = await inflated(await writePdf(pages, {}))
    const codes = [...out.matchAll(/<([0-9a-f]+)>/g)].map((m) => m[1]).join('')
    expect(codes).toBe('616263')
  })
})
