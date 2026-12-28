/** Symbol / Wingdings text: the characters of these fonts sit in U+F020…U+F0FF; where Unicode has the glyph, it is used instead */

// Adobe Symbol encoding, 0x20…0xFF (a space where the font has no glyph)
const SYMBOL =
  ' !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼ ' +
  ' '.repeat(32) +
  '€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪ 〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭ '

// the Wingdings glyphs that have a Unicode counterpart in common use (pictograms, bullets, check marks, arrows)
const WINGDINGS: Record<number, string> = {
  0x21: '✏', 0x22: '✂', 0x23: '✁', 0x28: '☎', 0x29: '✆', 0x2a: '✉', 0x36: '⌛', 0x37: '⌨', 0x46: '✌', 0x4a: '☺', 0x4c: '☹', 0x4e: '☠', 0x4f: '⚐',
  0x51: '✈', 0x52: '☼', 0x54: '❄', 0x58: '✠', 0x59: '✡', 0x5a: '☪', 0x5b: '☯', 0x5d: '☸', 0x5e: '♈', 0x61: '♌', 0x6c: '●', 0x6d: '❍', 0x6e: '■',
  0x6f: '□', 0x70: '◻', 0x71: '❑', 0x72: '❒', 0x75: '◆', 0x76: '❖', 0x77: '⬥', 0x78: '⌧', 0x79: '⍓', 0x7a: '⌘', 0x7b: '❀', 0x7c: '✿', 0x7d: '❝', 0x7e: '❞',
  0xa1: '○', 0xa7: '▪', 0xa8: '◻', 0xab: '★', 0xac: '✪', 0xd8: '➢', 0xe0: '➔', 0xe8: '➔', 0xf0: '⇨', 0xfb: '✗', 0xfc: '✓', 0xfd: '☒', 0xfe: '☑',
}

// Webdings, Wingdings 2 and 3: the few whose counterpart is certain (media and check marks, squares, triangles)
const WEBDINGS: Record<number, string> = { 0x33: '◄', 0x34: '►', 0x35: '▲', 0x36: '▼', 0x61: '✔', 0x67: '■', 0x72: '✖' }
const WINGDINGS_2: Record<number, string> = { 0x4f: '✗', 0x50: '✓', 0x52: '☑' }
const WINGDINGS_3: Record<number, string> = { 0x70: '▲', 0x71: '▼', 0x74: '◄', 0x75: '►' }

/** whether the font named is one whose characters are pictures */
export const isSymbolFont = (font: string | undefined): boolean => /^(symbol|webdings|wingdings( [23])?)$/i.test(font?.trim() ?? '')

/** what the character at code `c` (0x20-0xFF) of a symbol font shows as in Unicode; undefined: no counterpart here */
function glyphOf(font: string, c: number): string | undefined {
  const f = font.toLowerCase().trim()
  const m = f === 'symbol' ? SYMBOL[c - 0x20] : (f === 'wingdings' ? WINGDINGS : f === 'wingdings 2' ? WINGDINGS_2 : f === 'wingdings 3' ? WINGDINGS_3 : f === 'webdings' ? WEBDINGS : undefined)?.[c]
  return m === ' ' ? undefined : m
}

/**
 * `text` as it shows when its private-use characters are those of the symbol font `font`: each with a Unicode
 * counterpart becomes it, one UTF-16 unit for one, the others stay (for the font to draw). What is saved, copied from
 * the model or edited keeps the original characters.
 */
export function symbolShown(text: string, font: string): string {
  return text.replace(/[\uF020-\uF0FF]/g, (c) => glyphOf(font, c.charCodeAt(0) - 0xf000) ?? c)
}

/**
 * `text` set in the font `font` with the characters it has no Unicode glyph for left as they are (U+F0xx, shown in the font).
 * Other fonts' text comes back unchanged.
 */
export function symbolToUnicode(text: string, font: string | undefined): string {
  const f = font?.toLowerCase().trim()
  return f === 'symbol' || f === 'wingdings' ? symbolShown(text, f) : text
}
