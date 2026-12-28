/**
 * HTML → paragraphs of formatted runs: clipboard HTML (main thread, parsed by the browser's DOMParser) and HTML files
 * (also in the worker, where a small DOM-free parser reads them).
 */
import { awayWords, cleanAlt, outsidePicture } from './docx/away'
import type { Inline, RunSet, RunStyle, TexMath } from './docx/types'
import { cssFont } from './fonts'
import { safeHref } from './url'
import { dict } from './dict'

/** elements inside one another, at most (as in browsers); the code that reads the tree walks it by calling itself */
const MAX_HTML_DEPTH = 512

export interface PastedPara {
  runs: Inline[]
  heading?: number
  list?: 'bullet' | 'number'
  /** nesting of the list item (0: first level), when deeper */
  level?: number
  /** the first item of a numbered list: the number it has (`<ol start>`, else 1) */
  start?: number
  /** the `<ul>` / `<ol>` the item is one of: the same object for every item of a list, so a numbered one goes on counting after what stands between two of them */
  listId?: object
  /** `rich` only: a table, in place of a paragraph (`runs` is empty) */
  table?: PastedCell[][]
  /** the table has lines between its cells (a `border` attribute or style) */
  border?: boolean
  /** an empty line of the text (`<p><br></p>`), not a block with nothing in it: the look its line has */
  blank?: RunSet
}

/** a cell of a pasted table, with the paragraphs it holds */
export interface PastedCell {
  colSpan: number
  rowSpan: number
  paras: PastedPara[]
  /** background color, '#rrggbb' (`bgcolor`, `background-color`) */
  fill?: string
}

/** `rich` only: pictures are runs with the data: URL as `target` (size 0 when the HTML gives none) */
const DATA_IMG = /^data:image\/(?:png|jpe?g|gif|webp|bmp|svg\+xml)[;,]/i
const MAX_IMG = 25_000_000

type StyleKey = 'fontWeight' | 'fontStyle' | 'textDecoration' | 'textDecorationLine' | 'color' | 'backgroundColor' | 'fontSize' | 'fontFamily' | 'verticalAlign' | 'width' | 'height'
type HStyle = Partial<Record<StyleKey, string>>

/** What the conversion reads of a node: a DOM node, or one of the light parser's */
interface HNode {
  readonly nodeType: number
  readonly textContent: string | null
  readonly childNodes: ArrayLike<HNode>
}
interface HElement extends HNode {
  readonly tagName: string
  readonly style: HStyle
  getAttribute(name: string): string | null
}

/** `hidden`: inside an element that is not shown (its pictures say nothing). `box`: the background of the box the text is in, which is not the text's (`layout`): given to text too light to read without it */
type Ctx = RunStyle & { href?: string; fontName?: string; box?: string; mk?: string; paste?: boolean; hidden?: boolean }

/** elements that are paragraphs, or hold them */
const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'TR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'UL', 'OL', 'TABLE', 'TBODY', 'THEAD', 'DL', 'DT', 'DD', 'FIGURE'])
/** elements that end the paragraph before them and the one in them, and are none themselves (`rich`) */
const PARTS = new Set(['CENTER', 'NAV', 'ASIDE', 'MAIN', 'ADDRESS', 'FORM', 'FIELDSET', 'DETAILS', 'HR', 'BODY', 'HTML'])
/** how such an element says that it is part of the sentence it is in */
const INLINE = /^(?:inline|contents)/i
const SKIP = new Set(['SCRIPT', 'STYLE', 'HEAD', 'TITLE', 'META', 'LINK', 'NOSCRIPT', 'TEMPLATE'])
/**
 * A paragraph or `div`, first in a list item, holds the item's own text (`<li><p>`): no paragraph of its own. Not a
 * heading: the item would be a heading and a list item at once, and a web page written from it keeps only the item.
 */
const ITEM_TEXT = /^(?:P|DIV)$/

function hex(color: string | null | undefined): string | undefined {
  if (!color) return undefined
  const c = color.trim().toLowerCase()
  if (/^#[0-9a-f]{6}$/.test(c)) return c
  if (/^#[0-9a-f]{3}$/.test(c)) return '#' + [...c.slice(1)].map((x) => x + x).join('')
  const m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/.exec(c)
  if (m) {
    if (m[4] !== undefined && Number(m[4]) === 0) return undefined
    return '#' + [m[1], m[2], m[3]].map((v) => Number(v).toString(16).padStart(2, '0')).join('')
  }
  return undefined
}

function sizePt(v: string): number | undefined {
  const m = /^([\d.]+)(pt|px|em|rem)?$/.exec(v.trim())
  if (!m) return undefined
  const n = Number(m[1])
  return m[2] === 'px' ? n * 0.75 : m[2] === 'em' || m[2] === 'rem' ? n * 11 : n
}

function styleOf(el: HElement, base: Ctx): Ctx {
  const s: Ctx = { ...base }
  // (from the clipboard of a document read from Markdown: see `Run.mk` of markdown/held)
  const mk = base.paste ? el.getAttribute('data-oe-mk') : null
  if (mk && /^[\da-f]+\.\d+(~[\da-z]+)?( [\da-f]+\.\d+(~[\da-z]+)?)*$/.test(mk)) s.mk = mk
  switch (el.tagName) {
    case 'B':
    case 'STRONG':
      s.b = true
      break
    case 'I':
    case 'EM':
      s.i = true
      break
    case 'U':
    case 'INS':
      s.u = 'single'
      break
    case 'S':
    case 'STRIKE':
    case 'DEL':
      s.strike = true
      break
    case 'SUP':
      s.va = 'sup'
      break
    case 'SUB':
      s.va = 'sub'
      break
    case 'A': {
      const href = safeHref(el.getAttribute('href')?.trim())
      if (href) {
        s.href = href
        s.u = 'single'
        s.color = '#0563c1'
      }
      break
    }
    case 'FONT': {
      const c = hex(el.getAttribute('color'))
      if (c) s.color = c
      const f = el.getAttribute('face')
      if (f) s.fontName = f.split(',')[0].replace(/['"]/g, '').trim()
      break
    }
    case 'CODE':
    case 'KBD':
      s.fontName = 'Courier New'
      break
  }
  const st = el.style
  if (st.fontWeight) s.b = st.fontWeight === 'bold' || st.fontWeight === 'bolder' || Number(st.fontWeight) >= 600
  if (st.fontStyle) s.i = st.fontStyle === 'italic' || st.fontStyle === 'oblique'
  const deco = `${st.textDecoration ?? ''} ${st.textDecorationLine ?? ''}`
  if (deco.includes('underline')) s.u = 'single'
  if (deco.includes('line-through')) s.strike = true
  if (st.textDecoration === 'none' && el.tagName !== 'A') s.u = undefined
  const c = hex(st.color)
  if (c) s.color = c
  const bg = hex(st.backgroundColor)
  if (bg && bg !== '#ffffff') s.hl = bg
  if (st.fontSize) {
    const pt = sizePt(st.fontSize)
    if (pt && pt >= 4 && pt <= 200) s.sz = Math.round(pt * 2) / 2
  }
  if (st.fontFamily) s.fontName = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim()
  if (st.verticalAlign === 'super') s.va = 'sup'
  else if (st.verticalAlign === 'sub') s.va = 'sub'
  if (!s.hidden && hides(el)) s.hidden = true
  return s
}

/** all that the `style` attribute of an element says, also what `HStyle` has no name for */
const cssOf = (el: HElement) => parseStyle(el.getAttribute('style') ?? '') as Record<string, string | undefined>

const NOTHING = /^(?:0+\.?0*|\.0+)(?:%|[a-z]+)?$/i
/**
 * Whether an element is not shown, with all it holds: as newsletters hide the text a list of messages previews. (Not
 * one with letters of no size: that closes the gaps between pictures; nor `mso-hide`, which is for Outlook alone.)
 */
function hides(el: HElement): boolean {
  if (el.getAttribute('hidden') !== null) return true
  const st = cssOf(el)
  const none = (v: string | undefined) => v !== undefined && NOTHING.test(v)
  const cut = [st.overflow, st.overflowX, st.overflowY].some((v) => /^(?:hidden|clip)\b/i.test(v ?? ''))
  return /^none$/i.test(st.display ?? '') || /^(?:hidden|collapse)$/i.test(st.visibility ?? '') || none(st.opacity) || (cut && [st.maxHeight, st.height, st.maxWidth, st.width].some(none))
}

/** whether a color is too light to read on a white page */
function light(color: string | undefined): boolean {
  const m = color && /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color)
  if (!m) return false
  const [r, g, b] = [m[1], m[2], m[3]].map((h) => parseInt(h, 16) / 255)
  return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.75
}

function toRun(text: string, c0: Ctx): Inline {
  // (light text on a box's dark background keeps that background, or it would not be seen)
  const c: Ctx = c0.box && !c0.hl && light(c0.color) && !light(c0.box) ? { ...c0, hl: c0.box } : c0
  const { href, fontName, box: _box, mk, paste: _paste, hidden: _hidden, ...rest } = c
  const s: RunStyle = { ...rest }
  if (fontName) s.font = cssFont(fontName)
  const d: RunSet = {}
  if (c.b !== undefined) d.b = c.b
  if (c.i !== undefined) d.i = c.i
  if (c.u) d.u = c.u
  if (c.strike) d.strike = true
  if (c.color) d.color = c.color
  if (c.sz) d.sz = c.sz
  if (fontName) d.font = fontName
  if (c.hl) d.hl = c.hl
  if (c.va) d.va = c.va
  return { t: 'text', text, s, d: Object.keys(d).length ? d : undefined, href, ...(mk ? { mk } : {}) } as Inline
}

/** an attribute or style that makes a picture a dot or a line: no width, or one pixel */
const thin = (v: string | null | undefined): boolean => /^[01](?:\.\d*)?(?:p[xt])?(?![\w.%])/i.test((v ?? '').trim())

/**
 * What stands for a picture that is not loaded: its alternative text, in brackets, as mail programs show it. '' for one
 * with nothing to say: without that text, one pixel wide or high (it counts who reads, or spaces the layout; the style
 * is what holds, not the attribute), or hidden, by itself or by what it is in (`c`).
 */
function altWords(img: HElement, c: Ctx): string {
  const alt = cleanAlt(img.getAttribute('alt') ?? '').trim()
  const st = img.style
  const unseen = c.hidden || hides(img) || thin(st.width || img.getAttribute('width')) || thin(st.height || img.getAttribute('height'))
  return alt && !unseen ? `[${alt}]` : ''
}

/** the text of a node and what is inside it (the light parser's elements have no textContent) */
function textOf(n: HNode): string {
  return n.nodeType === 3 ? (n.textContent ?? '') : Array.from(n.childNodes).map(textOf).join('')
}

const TEX_ENCODING = /^(?:application\/x-tex|application\/x-latex|text\/x-tex|text\/x-latex|tex|latex)$/i

/** the TeX of a MathML element, from its TeX annotation; null when it has none */
function texAnnotation(n: HNode): string | null {
  for (const k of Array.from(n.childNodes)) {
    if (k.nodeType !== 1) continue
    const e = k as HElement
    if (e.tagName.toUpperCase() === 'ANNOTATION' && TEX_ENCODING.test((e.getAttribute('encoding') ?? '').trim())) return textOf(e)
    const inner = texAnnotation(e)
    if (inner !== null) return inner
  }
  return null
}

/** whether the marker text Word writes in front of a list paragraph ("1.", "a)", "(i)") numbers, as opposed to a bullet ("·", "o", "§") */
const NUMBERED = /^\(?[\dA-Za-z]{1,4}[.)]$/

/** a size in an attribute or style: px or pt (no unit: px), in points */
function lengthPt(v: string | null | undefined): number {
  // (the spaces after the number are read by one part only: by two, every way to share them was tried)
  const m = /^\s*([\d.]+)\s*(?:(px|pt)\s*)?$/i.exec(v ?? '')
  return m ? Math.round(Number(m[1]) * (m[2]?.toLowerCase() === 'pt' ? 1 : 0.75) * 10) / 10 : 0
}

/** the level Word gives a list paragraph (`mso-list: l0 level2 lfo1`), looked for once in each declaration */
function msoLevel(css: string): RegExpExecArray | null {
  for (const decl of css.split(';')) {
    const at = decl.search(/mso-list:/i)
    const m = at < 0 ? null : /level(\d+)/i.exec(decl.slice(at + 'mso-list:'.length))
    if (m) return m
  }
  return null
}

/** whether a style gives its element a border: a `border` that is not none, hidden or of no width ("0", "0px") */
function styledBorder(style: string): boolean {
  // (the last one said is the one that holds)
  const value = [...style.matchAll(/(?:^|;)\s*border\s*:\s*([^;]*)/gi)].at(-1)?.[1].trim()
  if (!value) return false
  return !value.split(/\s+/).some((part) => /^(?:none|hidden|(?:0+(?:\.0*)?|\.0+)[a-z%]*)$/i.test(part))
}

/**
 * Converts HTML (clipboard from Word, Google Docs, web pages; .html files) into paragraphs of formatted runs (`dom`: false reads it with the light parser also where DOMParser exists, as the worker does).
 * `rich` (the clipboard, mail): data: pictures come out as picture runs and, with `tables`, tables as `table` paragraphs; else a table is flattened to tab-separated lines. A picture that does not come out is its alternative text, and a paragraph ends at a `<center>`, a `<form>`… too (`PARTS`). Without it (a file) pictures are left out, and those elements are read through: the save of an HTML file cuts its source by the same rules (see plainmerge.ts).
 * `paste`: a paste into the editor, where what our own clipboard says (`data-oe-*`) counts and a picture that
 * does not come out leaves nothing; in a file or a mail it does not.
 * `layout` (a mail message): a table of one column that holds tables lays the page out (a newsletter's): its cells come
 * one after the other, the tables in them as tables; the background of a block (a cell, a box) is not the text's
 */
export function htmlToParas(html: string, dom = true, rich?: { tables: boolean; layout?: boolean; paste?: boolean }): PastedPara[] {
  const body: HNode = dom && typeof DOMParser !== 'undefined' ? new DOMParser().parseFromString(html, 'text/html').body : parseHtml(html)
  return convert(body, rich?.paste ? { paste: true } : {}, !!rich, !!rich?.tables, !!rich?.layout)
}

/** elements whose background is a box's, not the text's (`layout`) */
const BOXES = new Set([...BLOCK, ...PARTS, 'TD', 'TH', 'TFOOT'])

/** the style of an element; with `layout`, the background of a box is left to the box */
function styleIn(el: HElement, base: Ctx, layout: boolean): Ctx {
  const s = styleOf(el, base)
  if (layout && BOXES.has(el.tagName)) {
    // (as `background-color`, or the `bgcolor` newsletters still write)
    const own = s.hl !== base.hl ? s.hl : hex(el.getAttribute('bgcolor'))
    if (own) s.box = own
    s.hl = base.hl
  }
  return s
}

/** whether an element has one of these inside it */
const holds = (el: HElement, tags: Set<string>): boolean => Array.from(el.childNodes).some((k) => k.nodeType === 1 && (tags.has((k as HElement).tagName) || holds(k as HElement, tags)))
const TABLES = new Set(['TABLE'])
const SHOWN = new Set(['TABLE', 'IMG'])

/**
 * A table that lays a page out (`layout`): one that holds tables, and has one column of content (cells left empty for
 * margins apart). Its rows are taller than a page more often than not: they are read as the content they hold.
 */
const laysOut = (table: HElement): boolean =>
  holds(table, TABLES) && tableRows(table).every((tr) => cellsOf(tr).filter((td) => textOf(td).trim() || holds(td, SHOWN)).length <= 1)

function convert(root: HNode, base: Ctx, rich: boolean, tables: boolean, layout = false): PastedPara[] {
  const out: PastedPara[] = []
  let cur: PastedPara | null = null
  const para = (props: Partial<PastedPara> = {}) => {
    cur = { runs: [], ...props }
    out.push(cur)
    return cur
  }
  /** an `<ol start>` being read: the number of its first item, at the depth of its items */
  let olStart: { depth: number; n: number } | null = null
  /** the paragraph of the list item opened last */
  let item: PastedPara | null = null
  /** `item` while it has nothing in it but the white space of the source */
  const emptyItem = () => (item && item.runs.every((r) => r.t === 'text' && r.text === ' ') ? item : null)
  const walk = (node: HNode, c: Ctx, list: 'bullet' | 'number' | undefined, depth: number, pre: boolean, listId?: object) => {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType === 3) {
        let text = child.textContent ?? ''
        if (!pre) text = text.replace(/[\s ]+/g, (m) => (m.includes(' ') && m.length === 1 ? ' ' : ' '))
        if (!text || (!pre && !cur && !text.trim())) continue
        ;(cur ?? para()).runs.push(toRun(text, c))
        continue
      }
      if (child.nodeType !== 1) continue
      const el = child as HElement
      if (SKIP.has(el.tagName)) continue
      const css = el.getAttribute('style') ?? ''
      // Word writes the list marker as text of its own, in an element it marks to be ignored: the paragraph is the item
      if (/mso-list:\s*ignore/i.test(css)) {
        if (cur) markers.set(cur, textOf(el).replace(/\s+/g, ''))
        continue
      }
      if (el.tagName === 'BR') {
        ;(cur ?? para()).runs.push(toRun('\n', c))
        continue
      }
      // MathML that says its TeX (a Markdown formula, ours copied, KaTeX / Wikipedia): the formula; other MathML: its text
      if (el.tagName.toUpperCase() === 'MATH') {
        const tex = texAnnotation(el)
        if (tex !== null) {
          const math: TexMath = { tex, delim: el.getAttribute('display') === 'block' ? '$$' : '$' }
          ;(cur ?? para()).runs.push({ t: 'ref', text: tex.trim(), s: c.sz ? { sz: c.sz } : {}, math })
          continue
        }
      }
      // a picture a Markdown file names by an address, ours copied (see docx/away.ts): one item again
      const away = c.paste ? outsidePicture(el.getAttribute('data-oe-pic'), el.getAttribute('data-oe-alt')) : null
      // (it stands for the element whole: only for one that holds those words and nothing else)
      if (away && Array.from(el.childNodes).every((k) => k.nodeType !== 1) && cleanAlt(textOf(el)) === cleanAlt(awayWords(away))) {
        const linked = el.getAttribute('data-oe-linked') !== null && c.href
        const { mk } = styleOf(el, c)
        ;(cur ?? para()).runs.push({ t: 'img', target: '', w: 0, h: 0, ...away, ...(linked ? { href: c.href } : {}), ...(mk ? { mk } : {}) } as Inline)
        continue
      }
      if (el.tagName === 'IMG' && rich) {
        const src = (el.getAttribute('src') ?? '').trim()
        const words = c.paste ? '' : altWords(el, c)
        if (DATA_IMG.test(src) && src.length <= MAX_IMG) {
          const st = el.style
          ;(cur ?? para()).runs.push({ t: 'img', target: src, w: lengthPt(el.getAttribute('width') ?? st.width), h: lengthPt(el.getAttribute('height') ?? st.height), alt: el.getAttribute('alt') || undefined, ...(c.href && !c.paste ? { href: c.href } : {}) } as Inline)
        } else if (words) (cur ?? para()).runs.push(toRun(words, c))
        continue
      }
      if (el.tagName === 'TABLE' && tables) {
        cur = null
        if (layout && laysOut(el)) {
          const tc = styleIn(el, c, true)
          const within = new Map<HElement, HElement>()
          for (const tr of tableRows(el, within)) {
            const part = within.get(tr)
            for (const cell of cellsOf(tr)) {
              walk(cell, styleIn(cell, styleIn(tr, part ? styleIn(part, tc, true) : tc, true), true), list, depth, pre, listId)
              cur = null
            }
          }
          continue
        }
        const border = /^\s*[1-9]/.test(el.getAttribute('border') ?? '') || styledBorder(el.getAttribute('style') ?? '')
        out.push({ runs: [], table: tableOf(el, c, rich, layout), ...(border ? { border } : {}) })
        continue
      }
      if (el.tagName === 'TD' || el.tagName === 'TH') {
        if (cur && (cur as PastedPara).runs.length) (cur as PastedPara).runs.push(toRun('\t', c))
        walk(el, styleIn(el, c, layout), list, depth, pre, listId)
        continue
      }
      const st = styleIn(el, c, layout)
      if (BLOCK.has(el.tagName)) {
        const isList = el.tagName === 'UL' || el.tagName === 'OL'
        const nextList = el.tagName === 'UL' ? 'bullet' : el.tagName === 'OL' ? 'number' : list
        const nextDepth = isList ? depth + 1 : depth
        let made: PastedPara | undefined
        const own = cur && cur === item && ITEM_TEXT.test(el.tagName) ? emptyItem() : null
        if (own) {
          own.runs.length = 0
        } else if (!isList && el.tagName !== 'TABLE' && el.tagName !== 'TBODY' && el.tagName !== 'THEAD') {
          const h = /^H([1-6])$/.exec(el.tagName)
          made = para({ heading: h ? Number(h[1]) : undefined, list: el.tagName === 'LI' ? nextList ?? 'bullet' : undefined, level: el.tagName === 'LI' && depth > 1 ? depth - 1 : undefined })
          if (el.tagName === 'LI') {
            item = made
            if (listId) made.listId = listId
          }
          if (el.tagName === 'LI' && olStart?.depth === depth) {
            made.start = olStart.n
            olStart = null
          }
        } else endText()
        if (el.tagName === 'OL') {
          // (a blank `start` is none, as in a browser; `Number` would read it as 0)
          const n = Number(el.getAttribute('start')?.trim() || 1)
          // (every one: two lists one after the other are two lists, the second counting from 1 again)
          olStart = { depth: nextDepth, n: Number.isInteger(n) && n >= 0 && n <= 32767 ? n : 1 }
        }
        walk(el, st, nextList, nextDepth, pre || el.tagName === 'PRE', isList ? {} : listId)
        // a Word list paragraph: "mso-list: l0 level2 lfo1"
        const mso = made && !made.list && !made.heading ? msoLevel(css) : null
        if (made && mso) {
          made.list = NUMBERED.test(markers.get(made) ?? '') ? 'number' : 'bullet'
          if (Number(mso[1]) > 1) made.level = Math.min(8, Number(mso[1]) - 1)
        }
        // (an empty first block leaves the item waiting for its text)
        cur = own && cur === own ? emptyItem() : null
        continue
      }
      const part = PARTS.has(el.tagName) && !INLINE.test(cssOf(el).display ?? '')
      if (part) endText()
      walk(el, st, list, depth, pre, listId)
      if (part) endText()
    }
  }
  /** what follows is a paragraph of its own (one with nothing in it yet waits on: the item of `<li><center>`) */
  const endText = () => {
    if (rich && cur?.runs.some((r) => r.t !== 'text' || r.text !== ' ')) cur = null
  }
  const markers = new Map<PastedPara, string>()
  walk(root, base, undefined, 0, false)
  // trim whitespace-only edges
  const trimEnd = (p: PastedPara) => {
    p.runs = p.runs.filter((r) => r.t !== 'text' || r.text)
    const last = p.runs[p.runs.length - 1]
    if (last?.t === 'text' && !(last.text = last.text.replace(/ +$/, ''))) p.runs.pop()
  }
  for (const p of out) {
    const first = p.runs[0]
    if (first?.t === 'text') first.text = first.text.replace(/^ +/, '')
    trimEnd(p)
    // A line break that ends a block ends its last line, and no line comes after it (in a document one does): `a<br>` is
    // one line, `<p><br></p>` an empty one.
    const last = p.runs[p.runs.length - 1]
    if (last?.t !== 'text' || !last.text.endsWith('\n')) continue
    last.text = last.text.slice(0, -1)
    trimEnd(p)
    if (!p.runs.length) p.blank = last.d ?? {}
  }
  const empty = (p: PastedPara) => !p.runs.length && !p.table && !p.blank
  // an item left out here (all it holds is a list, or a heading) is still counted: its list goes on from the next one.
  // (Counted in one pass, and the rest looked through once: a mail can hold any number of such lists)
  const counted = new Map<object, number>()
  let lead = 0
  for (; lead < out.length && empty(out[lead]); lead++) {
    const { listId, start } = out[lead]
    const n = listId && (start ?? counted.get(listId))
    if (listId && n !== undefined) counted.set(listId, Math.min(32767, n + 1))
  }
  out.splice(0, lead)
  for (const p of out) {
    if (!counted.size) break
    const n = p.listId && counted.get(p.listId)
    if (n === undefined) continue
    p.start ??= n
    counted.delete(p.listId!)
  }
  while (out.length && empty(out[out.length - 1])) out.pop()
  return out
}

/** the rows of a table (its TR elements, not those of tables inside its cells); `within`: gets the THEAD, TBODY or TFOOT each is in */
function tableRows(table: HElement, within?: Map<HElement, HElement>): HElement[] {
  const rows: HElement[] = []
  const find = (n: HNode) => {
    for (const k of Array.from(n.childNodes)) {
      if (k.nodeType !== 1) continue
      const t = (k as HElement).tagName
      if (t === 'TR') {
        rows.push(k as HElement)
        if (n !== table) within?.set(k as HElement, n as HElement)
      } else if (t === 'THEAD' || t === 'TBODY' || t === 'TFOOT') find(k)
    }
  }
  find(table)
  return rows
}

const cellsOf = (tr: HElement): HElement[] => Array.from(tr.childNodes).filter((k): k is HElement => k.nodeType === 1 && ((k as HElement).tagName === 'TD' || (k as HElement).tagName === 'TH'))

function tableOf(table: HElement, c: Ctx, rich: boolean, layout = false): PastedCell[][] {
  const span = (el: HElement, name: string, max: number) => Math.max(1, Math.min(max, parseInt(el.getAttribute(name) ?? '1', 10) || 1))
  const tc = styleIn(table, c, layout)
  const within = new Map<HElement, HElement>()
  return tableRows(table, within).map((tr) => {
    const part = within.get(tr)
    const rc = hides(tr) || (part && hides(part)) ? { ...tc, hidden: true } : tc
    return cellsOf(tr).map((el) => {
      const fill = hex(el.style.backgroundColor) ?? hex(el.getAttribute('bgcolor')) ?? hex(tr.style.backgroundColor) ?? hex(tr.getAttribute('bgcolor'))
      // a table inside a cell comes out as lines of text
      return { colSpan: span(el, 'colspan', 64), rowSpan: span(el, 'rowspan', 1000), paras: convert(el, styleIn(el, rc, layout), rich, false, layout), ...(fill ? { fill } : {}) }
    })
  })
}

export interface HtmlSheetMerge {
  r0: number
  c0: number
  r1: number
  c1: number
}

export interface HtmlSheet {
  name?: string
  rows: string[][]
  merges: HtmlSheetMerge[]
}

/**
 * Plain text of an HTML subtree (cell, caption, or the page around its tables), keeping <br> and block breaks as newlines.
 * With `onTable`, each data table is handed over with the text since the one before it, and the text after the last is returned.
 */
function plainCellText(root: HNode, onTable?: (table: HElement, before: string) => void): string {
  let parts: string[] = []
  const tidy = () =>
    parts
      .join('')
      .replace(/[ \r\f\u00a0]+/g, ' ')
      .replace(/ *\t */g, '\t')
      .replace(/ *\n */g, '\n')
      .replace(/\n+/g, '\n')
      .trim()
  const walk = (n: HNode, depth: number, pre: boolean) => {
    if (depth > MAX_HTML_DEPTH) return
    if (n.nodeType === 3) {
      if (n.textContent) parts.push(pre ? n.textContent : n.textContent.replace(/\s+/g, ' '))
      return
    }
    if (n.nodeType !== 1) return
    const tag = (n as HElement).tagName
    if (SKIP.has(tag) || tag === 'XML') return
    // (a single-column table that lays out the page is read through)
    if (tag === 'TABLE' && onTable && !laysOut(n as HElement)) {
      onTable(n as HElement, tidy())
      parts = []
      return
    }
    if (tag === 'BR') {
      parts.push('\n')
      return
    }
    if (tag === 'TR') {
      if (parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
      let firstCell = true
      for (const k of Array.from(n.childNodes)) {
        if (k.nodeType === 1 && ((k as HElement).tagName === 'TD' || (k as HElement).tagName === 'TH')) {
          if (!firstCell) parts.push('\t')
          firstCell = false
          for (const child of Array.from(k.childNodes)) walk(child, depth + 2, pre)
        } else if (k.nodeType !== 3 || k.textContent?.trim()) {
          walk(k, depth + 1, pre)
        }
      }
      if (parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
      return
    }
    const block = BLOCK.has(tag)
    if (block && parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
    for (const k of Array.from(n.childNodes)) walk(k, depth + 1, pre || tag === 'PRE')
    if (block && parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
  }
  for (const k of Array.from(root.childNodes)) walk(k, 0, false)
  return tidy()
}

const textRows = (text: string): string[][] =>
  text
    .split('\n')
    .map((l) => [l.trim()])
    .filter(([l]) => l)

/**
 * Extracts top-level HTML tables into spreadsheet sheets (one sheet per <table>, with colspan/rowspan merges).
 * The text around them is kept as rows: above the table it comes before, or below the last one.
 */
export function htmlToSheets(html: string): HtmlSheet[] {
  const root = parseHtml(html)
  const tables: { table: HElement; above: string[][] }[] = []
  const rest = textRows(plainCellText(root, (table, before) => tables.push({ table, above: textRows(before) })))
  if (!tables.length) return [{ rows: rest, merges: [] }]
  return tables.map(({ table, above }, i) => {
    const caption = Array.from(table.childNodes).find((k): k is HElement => k.nodeType === 1 && (k as HElement).tagName === 'CAPTION')
    const title = caption ? plainCellText(caption) : ''
    const name = (caption ? title : table.getAttribute('data-sheet-name') ?? table.getAttribute('title') ?? '').trim() || undefined
    const trs = tableRows(table)
    // a caption that does not fit a sheet name is kept whole
    const rows = title.length > 31 || /[\\/?*[\]:\n]/.test(title) ? [...above, ...textRows(title)] : above
    const top = rows.length
    const merges: HtmlSheetMerge[] = []
    // exclusive row index until which column c is covered by a rowspan from above
    const coveredUntil: number[] = []
    trs.forEach((tr, r) => {
      const row: string[] = []
      let c = 0
      const skipCovered = () => {
        while ((coveredUntil[c] ?? 0) > r) {
          row[c] = ''
          c++
        }
      }
      for (const td of cellsOf(tr)) {
        skipCovered()
        const wantAcross = Math.max(1, Math.min(100, parseInt(td.getAttribute('colspan') ?? '1', 10) || 1))
        // stop before any column already covered by a rowspan above so emitted merges never overlap
        let across = 1
        while (across < wantAcross && !((coveredUntil[c + across] ?? 0) > r)) across++
        const wantDown = Math.max(1, Math.min(10_000, parseInt(td.getAttribute('rowspan') ?? '1', 10) || 1))
        const down = Math.min(wantDown, trs.length - r)
        row[c] = plainCellText(td)
        for (let i = 1; i < across; i++) row[c + i] = ''
        if (down > 1) for (let i = 0; i < across; i++) coveredUntil[c + i] = r + down
        if (across > 1 || down > 1) merges.push({ r0: top + r, c0: c, r1: top + r + down - 1, c1: c + across - 1 })
        c += across
      }
      skipCovered()
      rows.push(row)
    })
    if (i === tables.length - 1) for (const row of rest) rows.push(row)
    return { ...(name ? { name } : {}), rows, merges }
  })
}

// ---------------------------------------------------------------- DOM-free parser (worker)

interface LElement extends HElement {
  childNodes: HNode[]
}

const VOID = new Set(['AREA', 'BASE', 'BR', 'COL', 'EMBED', 'HR', 'IMG', 'INPUT', 'KEYGEN', 'LINK', 'META', 'PARAM', 'SOURCE', 'TRACK', 'WBR'])
/** content is text up to the end tag (only TEXTAREA's is shown) */
const RAW = new Set(['SCRIPT', 'STYLE', 'TEXTAREA', 'TITLE', 'XMP', 'IFRAME', 'NOEMBED', 'NOFRAMES', 'NOSCRIPT'])
const HEAD_CONTENT = new Set(['BASE', 'LINK', 'META', 'NOSCRIPT', 'SCRIPT', 'STYLE', 'TEMPLATE', 'TITLE'])
/** start tags that end an open paragraph */
const ENDS_P = new Set([
  'ADDRESS', 'ARTICLE', 'ASIDE', 'BLOCKQUOTE', 'DD', 'DETAILS', 'DIV', 'DL', 'DT', 'FIELDSET', 'FIGCAPTION', 'FIGURE', 'FOOTER', 'FORM',
  'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'HEADER', 'HGROUP', 'HR', 'LI', 'MAIN', 'MENU', 'NAV', 'OL', 'P', 'PRE', 'SECTION', 'TABLE', 'UL',
])
const SCOPE = ['TABLE', 'TD', 'TH', 'CAPTION', 'HTML', 'TEMPLATE', 'OBJECT', 'BUTTON']
const HEADING = /^H[1-6]$/

/** HTML 4 Latin-1 entities, U+00A0 to U+00FF */
const LATIN1 =
  'nbsp iexcl cent pound curren yen brvbar sect uml copy ordf laquo not shy reg macr deg plusmn sup2 sup3 acute micro para middot cedil sup1 ordm raquo frac14 frac12 frac34 iquest ' +
  'Agrave Aacute Acirc Atilde Auml Aring AElig Ccedil Egrave Eacute Ecirc Euml Igrave Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml times Oslash Ugrave Uacute Ucirc Uuml Yacute THORN szlig ' +
  'agrave aacute acirc atilde auml aring aelig ccedil egrave eacute ecirc euml igrave iacute icirc iuml eth ntilde ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc uuml yacute thorn yuml'
const ENTITIES: Record<string, number> = dict({
  ...Object.fromEntries(LATIN1.split(' ').map((n, k) => [n, 0xa0 + k])),
  amp: 38, lt: 60, gt: 62, quot: 34, apos: 39,
  OElig: 338, oelig: 339, Scaron: 352, scaron: 353, Yuml: 376, fnof: 402, circ: 710, tilde: 732,
  ensp: 8194, emsp: 8195, thinsp: 8201, zwnj: 8204, zwj: 8205, lrm: 8206, rlm: 8207, ndash: 8211, mdash: 8212,
  lsquo: 8216, rsquo: 8217, sbquo: 8218, ldquo: 8220, rdquo: 8221, bdquo: 8222, dagger: 8224, Dagger: 8225, bull: 8226,
  hellip: 8230, permil: 8240, prime: 8242, Prime: 8243, lsaquo: 8249, rsaquo: 8250, euro: 8364, trade: 8482,
  larr: 8592, uarr: 8593, rarr: 8594, darr: 8595, harr: 8596, minus: 8722, infin: 8734, ne: 8800, le: 8804, ge: 8805,
})

export function decodeEntities(s: string): string {
  if (!s.includes('&')) return s
  return s.replace(/&(?:#(\d{1,7})|#[xX]([0-9a-fA-F]{1,6})|([A-Za-z][A-Za-z0-9]{1,7}));?/g, (m, dec?: string, hx?: string, name?: string) => {
    if (name) return ENTITIES[name] ? String.fromCharCode(ENTITIES[name]) : m
    const cp = dec ? Number(dec) : parseInt(hx!, 16)
    return cp > 0 && cp <= 0x10ffff && (cp < 0xd800 || cp > 0xdfff) ? String.fromCodePoint(cp) : '�'
  })
}

/** inline `style` declarations, camel-cased like CSSStyleDeclaration's properties */
function parseStyle(css: string | null): HStyle {
  const st: Record<string, string> = {}
  if (!css) return st
  for (const decl of css.split(';')) {
    const k = decl.indexOf(':')
    if (k < 0) continue
    const prop = decl.slice(0, k).trim().toLowerCase()
    const v = decl.slice(k + 1).replace(/!\s*important\s*$/i, '').trim()
    if (!v) continue
    st[prop.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase())] = v
    if (prop === 'background') {
      const c = /#[0-9a-f]{3}(?:[0-9a-f]{3})?\b|rgba?\([^()]*\)/i.exec(v)
      if (c) st.backgroundColor ??= c[0]
    }
  }
  return st as HStyle
}

const ATTR = /([^\s"'<>/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g

function element(tagName: string, attrText: string): LElement {
  const attrs = new Map<string, string>()
  for (const m of attrText.matchAll(ATTR)) {
    const name = m[1].toLowerCase()
    if (!attrs.has(name)) attrs.set(name, decodeEntities(m[2] ?? m[3] ?? m[4] ?? ''))
  }
  return { nodeType: 1, tagName, textContent: null, childNodes: [], style: parseStyle(attrs.get('style') ?? null), getAttribute: (n) => attrs.get(n.toLowerCase()) ?? null }
}

/**
 * A forgiving HTML parser for where there is no DOMParser (the worker): elements, text and entities, with the
 * end tags HTML lets a file leave out (paragraphs, list items, table rows and cells, the head).
 */
export function parseHtml(html: string): HNode {
  const root = element('#ROOT', '')
  const stack: LElement[] = [root]
  const top = () => stack[stack.length - 1]
  const popTo = (k: number) => void (stack.length = Math.max(k, 1))
  /** closes the nearest open `tags` element, unless one of `until` comes first */
  const closeIn = (tags: string[], until: string[]) => {
    for (let k = stack.length - 1; k > 0; k--) {
      const t = stack[k].tagName
      if (tags.includes(t)) return popTo(k)
      if (until.includes(t)) return
    }
  }
  const leaveHead = () => closeIn(['HEAD'], [])
  const text = (raw: string) => {
    if (!raw) return
    if (/\S/.test(raw)) leaveHead()
    const t = decodeEntities(raw)
    const kids = top().childNodes
    const last = kids[kids.length - 1]
    if (last?.nodeType === 3) kids[kids.length - 1] = { nodeType: 3, textContent: last.textContent + t, childNodes: [] }
    else kids.push({ nodeType: 3, textContent: t, childNodes: [] })
  }
  const open = (tag: string, attrText: string) => {
    if (!HEAD_CONTENT.has(tag) && tag !== 'HEAD' && tag !== 'HTML') leaveHead()
    if (ENDS_P.has(tag)) closeIn(['P'], SCOPE)
    if (tag === 'LI') closeIn(['LI'], [...SCOPE, 'UL', 'OL'])
    else if (tag === 'DD' || tag === 'DT') closeIn(['DD', 'DT'], [...SCOPE, 'DL'])
    else if (tag === 'TR') closeIn(['TR'], ['TABLE', 'THEAD', 'TBODY', 'TFOOT'])
    else if (tag === 'TD' || tag === 'TH') closeIn(['TD', 'TH'], ['TR', 'TABLE'])
    else if (tag === 'THEAD' || tag === 'TBODY' || tag === 'TFOOT') closeIn(['THEAD', 'TBODY', 'TFOOT'], ['TABLE'])
    else if (tag === 'OPTION') closeIn(['OPTION'], ['SELECT'])
    else if (HEADING.test(tag) && HEADING.test(top().tagName)) stack.pop()
    const el = element(tag, attrText)
    top().childNodes.push(el)
    // nested deeper than a browser's own parser allows: what follows stays at this depth
    if (!VOID.has(tag) && stack.length < MAX_HTML_DEPTH) stack.push(el)
  }
  const n = html.length
  let i = html.charCodeAt(0) === 0xfeff ? 1 : 0
  while (i < n) {
    const lt = html.indexOf('<', i)
    if (lt < 0) {
      text(html.slice(i))
      break
    }
    text(html.slice(i, lt))
    i = lt
    if (html.startsWith('<!--', i)) {
      const e = html.indexOf('-->', i + 4)
      i = e < 0 ? n : e + 3
      continue
    }
    const next = html[i + 1]
    if (next === '!' || next === '?') {
      const e = html.indexOf('>', i)
      i = e < 0 ? n : e + 1
      continue
    }
    const end = next === '/'
    const nameAt = i + (end ? 2 : 1)
    const m = /^[A-Za-z][^\s/>]*/.exec(html.slice(nameAt, nameAt + 64))
    if (!m) {
      text('<')
      i++
      continue
    }
    // the tag ends at the first ">" outside a quoted attribute value
    let j = nameAt + m[0].length
    for (let q = ''; j < n; j++) {
      const ch = html[j]
      if (q) {
        if (ch === q) q = ''
      } else if (ch === '"' || ch === "'") q = ch
      else if (ch === '>') break
    }
    const tag = m[0].toUpperCase()
    const attrText = html.slice(nameAt + m[0].length, j)
    i = j + 1
    if (end) {
      for (let k = stack.length - 1; k > 0; k--) if (stack[k].tagName === tag) {
        popTo(k)
        break
      }
      continue
    }
    open(tag, attrText)
    if (RAW.has(tag)) {
      const close = new RegExp(`</${tag}[\\s/>]`, 'ig')
      close.lastIndex = i
      const e = close.exec(html)
      const content = html.slice(i, e ? e.index : n)
      if (tag === 'TEXTAREA') text(content.replace(/^\r?\n/, ''))
      stack.pop()
      i = e ? (html.indexOf('>', e.index) + 1 || n) : n
    } else if (tag === 'PRE' || tag === 'LISTING') {
      // a newline right after the start tag is not content
      if (html[i] === '\r') i++
      if (html[i] === '\n') i++
    }
  }
  return root
}
