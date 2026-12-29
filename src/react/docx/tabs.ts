/**
 * Tab stops. The browser lays the text out and only knows tabs every so many spaces from where the text of the
 * paragraph starts: that is where a tab of a Word document goes when the paragraph sets no stop and is not indented
 * (the document's default tab stop is its tab size). Else (the paragraph sets its own stops, holds an absolute position
 * tab, is indented: the default stops count from the text margin, and a hanging indent is a stop; or a tab has a line
 * under or through it, which a browser does not draw under a tab) each of its tabs is an element of no width of its
 * own, with the gap that brings the text after it to the stop before it: to the left of it, centered on it, ending at
 * it, or with its decimal symbol on it. Done on the elements as they are drawn (and as they are measured), again
 * after every change. A slide's paragraphs with tabs are laid out the same way.
 */
import { createElement, type ReactNode } from 'react'
import { decimalAt } from '../../core/decimal'
import type { ParaStyle } from '../../core/docx/types'

const PX = 96 / 72

type AbsTab = { a: string; indent?: boolean; ld?: string }

/**
 * Text with each of its tabs an element of its own, given its width by `layoutTabs`. An absolute position tab says
 * where it goes: `ptab` is the first tab's, `tabs` each one's when there are several (null: a tab to the next stop).
 */
export function tabPieces(text: string, ptab?: AbsTab, tabs?: (AbsTab | null)[]): ReactNode {
  if (!text.includes('\t')) return text
  const out: ReactNode[] = []
  text.split('\t').forEach((part, i) => {
    if (i > 0) {
      const abs = tabs ? tabs[i - 1] : i === 1 ? ptab : undefined
      out.push(createElement('span', { key: i, className: 'de-tabchar', 'data-ptab': abs?.a, 'data-rel': abs?.indent ? 'indent' : undefined, 'data-ld': abs?.ld }, '\t'))
    }
    if (part) out.push(part)
  })
  return out
}
/** where a tab goes without a stop set, in a document that does not say: the next half inch */
const DEFAULT_STOP = 36 * PX

/** the default tab stop of the document: the tab size of its paragraphs (a length) */
const defaultStop = (size: string | undefined) => (/px$/.test(size ?? '') && parseFloat(size!) >= 1 ? parseFloat(size!) : DEFAULT_STOP)

interface Stop {
  /** px from the text margin */
  pos: number
  a: string
  ld?: string
}

/** `data-tabs` of a paragraph element: "pos,a,ld;…" (pt), empty when it only holds absolute position tabs */
export function tabsAttr(tabs: { pos: number; a: string; ld?: string }[] | undefined): string {
  return (tabs ?? []).map((t) => `${+t.pos.toFixed(2)},${t.a}${t.ld ? ',' + t.ld : ''}`).join(';')
}

function stopsOf(attr: string): Stop[] {
  const out: Stop[] = []
  for (const part of attr.split(';')) {
    const [pos, a, ld] = part.split(',')
    if (a && Number.isFinite(Number(pos))) out.push({ pos: Number(pos) * PX, a, ld })
  }
  return out
}

/**
 * The width, on its first line, of what stands between the tab `from` and the tab `to` (the end of the paragraph
 * without one), px on screen; `upTo`: of so many characters of it (below 0: all). Read text by text: a range over the
 * elements between the two is not read the same by every browser.
 */
function widthBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined, upTo = -1): number {
  const doc = pel.ownerDocument
  const range = doc.createRange()
  const walker = doc.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let top: number | undefined
  let a = Infinity
  let b = -Infinity
  const add = (rects: Iterable<DOMRect>) => {
    for (const r of rects) {
      if (!r.width) continue
      top ??= r.top
      // (what goes on on the next line is not what stands at the stop)
      if (Math.abs(r.top - top) > r.height / 2) continue
      a = Math.min(a, r.left)
      b = Math.max(b, r.right)
    }
  }
  let started = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (n === from) started = true
    if (n === to) break
    if (!started || from.contains(n)) continue
    if (n.nodeType === 1) {
      // a picture, an equation, a drawing: its box, not what is in it (a cut picture holds a larger one)
      const e = n as Element
      const whole = e.matches('img, math, svg, .de-pic, .de-ddgm, .de-rule, .de-tbox')
      // (what floats over the page takes no width)
      if (whole && !e.matches('.de-float')) add([e.getBoundingClientRect()])
      if (whole) walker.currentNode = lastIn(e)
      continue
    }
    const len = n.textContent?.length ?? 0
    range.setStart(n, 0)
    range.setEnd(n, upTo < 0 ? len : Math.min(upTo, len))
    add(range.getClientRects())
    if (upTo >= 0 && (upTo -= len) < 0) break
  }
  return b > a ? b - a : 0
}

/** the last node of `n`'s content, `n` itself where it has none: where a walk goes on to pass it over */
const lastIn = (n: Node): Node => (n.lastChild ? lastIn(n.lastChild) : n)

/** the decimal symbol of the document, where that says it: `","` */
const symbolOf = (cs: CSSStyleDeclaration) => cs.getPropertyValue('--docx-decimal').trim().slice(1, -1) || undefined

/** the text between the tab `from` and the tab `to` (the end of the paragraph without one), up to a line break */
function textBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined): string {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = from
  let out = ''
  for (let n = walker.nextNode(); n && n !== to && !out.includes('\n'); n = walker.nextNode()) {
    if (n.nodeType === 3 && !from.contains(n)) out += n.nodeValue
    // (a slide's line break)
    else if (n.nodeName === 'BR') break
  }
  return out.split('\n', 1)[0]
}

/**
 * The layout of one paragraph's tabs, as steps: each reads the page and hands back what to write for it, so that the
 * paragraphs of a text can be read together before any is written (see `layoutParas`).
 */
function* tabSteps(pel: HTMLElement): Generator<() => void, void> {
  const tabs = tabsOf(pel)
  if (!tabs.length) return
  const stops = stopsOf(pel.dataset.tabs ?? '')
  // (a slide's tabs count from the paragraph's margin and the line they make is then aligned, as in its PDF: measured
  // with the line at the margin)
  const align = pel.classList.contains('de-p') ? undefined : pel.style.textAlign
  yield () => {
    if (align !== undefined) pel.style.textAlign = 'start'
    for (const t of tabs) {
      t.dataset.on = ''
      t.style.setProperty('--docx-gap', '0px')
    }
  }
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const px = (v: string) => parseFloat(v) || 0
  // (in a right-to-left paragraph everything is measured from the right)
  const rtl = cs.direction === 'rtl'
  const edge = px(rtl ? cs.borderRightWidth : cs.borderLeftWidth)
  // the text margins, and the paragraph's indents inside them (px of the page, before its zoom)
  const width = pel.clientWidth
  const indL = px(rtl ? cs.paddingRight : cs.paddingLeft)
  const indR = px(rtl ? cs.paddingLeft : cs.paddingRight)
  const every = defaultStop(cs.tabSize)
  const symbol = symbolOf(cs)
  for (const [i, t] of tabs.entries()) {
    const box = pel.getBoundingClientRect()
    const scale = pel.offsetWidth ? box.width / pel.offsetWidth : 1
    const own = t.getBoundingClientRect()
    const x = (rtl ? box.right - own.right : own.left - box.left) / (scale || 1) - edge
    let stop: Stop
    let leader: string | undefined
    const abs = t.dataset.ptab
    if (abs) {
      const [a, b] = t.dataset.rel === 'indent' ? [indL, width - indR] : [0, width]
      stop = { pos: abs === 'center' ? (a + b) / 2 : abs === 'right' ? b : a, a: abs, ld: t.dataset.ld }
    } else {
      // the next stop set; past the last one, the next default stop (they count from the text margin)
      const set = stops.find((s) => s.pos > x + 0.5)
      // (a hanging indent is a stop too: the text after a tab on the first line starts where the other lines do)
      if (x < indL - 0.5 && !(set && set.pos <= indL + 0.5)) stop = { pos: indL, a: 'left' }
      else stop = set ?? { pos: (Math.floor((x + 0.5) / every) + 1) * every, a: 'left' }
      leader = stop.ld
    }
    let w = stop.pos - x
    if (stop.a === 'center' || stop.a === 'right' || stop.a === 'decimal') {
      // (a number without a decimal symbol ends at the stop)
      const upTo = stop.a === 'decimal' ? decimalAt(textBetween(pel, t, tabs[i + 1]), symbol) : -1
      const seg = widthBetween(pel, t, tabs[i + 1], upTo) / (scale || 1)
      w -= stop.a === 'center' ? seg / 2 : seg
    }
    // the gap is a no-break space (see .de-tabchar): what it lacks to be that wide is added to it
    const gap = `${(Math.max(0, w) - own.width / (scale || 1)).toFixed(2)}px`
    yield () => {
      if (!abs) {
        if (leader) t.dataset.ld = leader
        else delete t.dataset.ld
      }
      t.style.setProperty('--docx-gap', gap)
    }
  }
  if (align !== undefined) yield () => (pel.style.textAlign = align)
}

/**
 * Lays out the tabs of paragraphs that do not move one another's text sideways: the first tab of each, then the second
 * of each, so that the page is laid out once for every tab of the longest line and not once for every tab.
 */
export function layoutParas(paras: Iterable<HTMLElement>) {
  let live = Array.from(paras, tabSteps)
  while (live.length) {
    const writes: (() => void)[] = []
    live = live.filter((p) => {
      const step = p.next()
      if (step.done) return false
      writes.push(step.value)
      return true
    })
    for (const write of writes) write()
  }
}

/**
 * What `layoutMarkers` needs of a list item: "place of its number,hanging indent;stops" (pt), the indent being one of the
 * stops. A stop the text does not start at has its kind after its place: `300r`, `300c`, `300d`.
 */
export function markAttr(ps: ParaStyle, hang: number): string {
  const indL = ps.indL ?? 0
  const kind: Record<string, string> = { right: 'r', center: 'c', decimal: 'd' }
  const stops = (ps.tabs ?? []).filter((t) => t.a !== 'clear').map((t) => ({ pos: t.pos, a: kind[t.a] ?? '' }))
  if (hang) stops.push({ pos: indL, a: '' })
  return `${+(indL + (ps.indFirst ?? 0)).toFixed(2)},${hang};${stops.sort((a, b) => a.pos - b.pos).map((x) => +x.pos.toFixed(2) + x.a).join(',')}`
}

/** the paragraph of a number's box */
const paraOf = (box: HTMLElement) => box.parentElement!.parentElement!

const tabsOf = (pel: HTMLElement) => Array.from(pel.querySelectorAll<HTMLElement>('.de-tabchar')).filter((t) => t.closest('.de-p, [data-tabs]') === pel)

/** where a line may end inside a text without spaces, or at one (not a no-break space): a hyphen, an ideograph */
const LINE_END = /[^\S\u00a0\u202f\u2007]|[\u00ad\u200b\u2010\u2013\u2014\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef-]|[\ud840-\ud8ff]/

/** whether the first word after the number of a list item is longer than a line (it is cut then, wherever it begins) */
function longWord(marker: HTMLElement, pel: HTMLElement, range: Range, scale: number): boolean {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = marker
  let w = 0
  /** the bottom of the line it begins on */
  let line: number | undefined
  let cut = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (marker.contains(n)) continue
    if (n.nodeType === 1) {
      if ((n as Element).matches('[data-obj], img, math, svg')) break
      continue
    }
    const text = n.nodeValue!
    const end = text.search(LINE_END)
    range.setStart(n, 0)
    range.setEnd(n, end < 0 ? text.length : end)
    const rects = range.getClientRects()
    for (const r of rects) {
      w += r.width
      // (it goes on on another line, inside this run or with this one)
      if (line === undefined) line = r.bottom
      else if ((r.top + r.bottom) / 2 > line) cut = true
    }
    if (end >= 0) break
  }
  // (one that stands on one line is not: most are)
  if (!cut) return false
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  return w / scale > pel.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0) + 0.5
}

/**
 * The room the numbers of list items take (`data-mark`): up to the tab stop after them. That is the hanging indent, which
 * the page has them at already, unless the number is wider or a stop is set before it. The text ends at a right stop, is
 * centred on a centre one, has its decimal point at a decimal one, as after any tab. The numbers are all read before
 * any is written: the page is laid out once for a list, however long (twice where such a stop is one's). An item that
 * begins with a word longer than a line begins it beside its number (`data-keep`).
 */
function layoutMarkers(root: ParentNode) {
  const markers = Array.from(root.querySelectorAll<HTMLElement>('.de-marker'))
  const all = Array.from(root.querySelectorAll<HTMLElement>('.de-marker-box[data-mark]'))
  const pel = markers[0]?.parentElement
  if (!pel) return
  const range = pel.ownerDocument.createRange()
  const scale = (pel.offsetWidth && pel.getBoundingClientRect().width / pel.offsetWidth) || 1
  const keep = markers.map((m) => longWord(m, m.parentElement!, range, scale))
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const every = defaultStop(cs.tabSize)
  const symbol = symbolOf(cs)
  const known = new Map<string, { at: number; hang: number; stops: { pos: number; a: string }[] }>()
  const read = (attr: string) => {
    const [own, stops] = attr.split(';')
    const [at, hang] = own.split(',').map(Number)
    const v = { at: at * PX, hang, stops: stops ? stops.split(',').map((x) => ({ pos: parseFloat(x) * PX, a: /[rcd]$/.exec(x)?.[0] ?? '' })) : [] }
    known.set(attr, v)
    return v
  }
  /** those whose text does not start at their stop: the number's width, the way from its end to the stop, the stop's kind */
  const later: { el: HTMLElement; w: number; way: number; a: string; tabs: HTMLElement[] }[] = []
  const takes = all.map((el): [room: string, half?: string] => {
    const num = el.firstElementChild as HTMLElement | null
    const jc = num?.dataset.jc
    range.selectNodeContents(num ?? el)
    const w = jc === 'right' ? 0 : range.getBoundingClientRect().width / scale / (jc ? 2 : 1)
    const half = jc === 'center' ? `${w.toFixed(2)}px` : undefined
    const attr = el.dataset.mark!
    if (!attr) return ['', half]
    const { at, hang, stops } = known.get(attr) ?? read(attr)
    const x = at + w + 0.01
    const stop = stops.find((s) => s.pos > x)
    if (stop?.a) {
      later.push({ el, w, way: stop.pos - at - w, a: stop.a, tabs: tabsOf(paraOf(el)) })
      return ['0px', half]
    }
    const to = stop?.pos ?? (Math.floor(x / every) + 1) * every
    return [Math.abs(to - at - hang * PX) < 0.05 ? `${hang}pt` : `${(to - at).toFixed(2)}px`, half]
  })
  markers.forEach((m, i) => m.hasAttribute('data-keep') !== keep[i] && m.toggleAttribute('data-keep', keep[i]))
  all.forEach((el, i) => {
    const [room, half] = takes[i]
    if (el.style.minWidth !== room) el.style.minWidth = room
    if (half !== undefined) (el.firstElementChild as HTMLElement).style.width = half
  })
  // (the text up to the next tab, whose own gap, laid out after this, is not to push it to the next line)
  for (const { tabs } of later) {
    for (const t of tabs) {
      t.dataset.on = ''
      t.style.setProperty('--docx-gap', '0px')
    }
  }
  const rooms = later.map(({ el, w, way, a, tabs }) => {
    const pel = paraOf(el)
    const seg = widthBetween(pel, el, tabs[0], a === 'd' ? decimalAt(textBetween(pel, el, tabs[0]), symbol) : -1) / scale
    return `${(w + Math.max(0, way - (a === 'c' ? seg / 2 : seg))).toFixed(2)}px`
  })
  later.forEach(({ el }, i) => (el.style.minWidth = rooms[i]))
}

/** lays out the numbers of list items under `root`, and the tabs of every paragraph whose tabs are elements (`data-tabs`: see `ParaView`) */
export function layoutTabs(root: ParentNode | null | undefined) {
  if (!root) return
  layoutMarkers(root)
  for (const pel of root.querySelectorAll<HTMLElement>('.de-p[data-tabs]')) layoutParas([pel])
}
