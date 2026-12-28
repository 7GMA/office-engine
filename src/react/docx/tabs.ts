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

const PX = 96 / 72

/** text with each of its tabs an element of its own: given its width by `layoutTabs` (the first one of an absolute position tab says where it goes) */
export function tabPieces(text: string, ptab?: { a: string; indent?: boolean; ld?: string }): ReactNode {
  if (!text.includes('\t')) return text
  const out: ReactNode[] = []
  text.split('\t').forEach((part, i) => {
    if (i > 0) {
      const abs = i === 1 ? ptab : undefined
      out.push(createElement('span', { key: i, className: 'de-tabchar', 'data-ptab': abs?.a, 'data-rel': abs?.indent ? 'indent' : undefined, 'data-ld': abs?.ld }, '\t'))
    }
    if (part) out.push(part)
  })
  return out
}
/** where a tab goes without a stop set, in a document that does not say: the next half inch */
const DEFAULT_STOP = 36 * PX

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
      // a picture, an equation: its box
      if ((n as Element).matches('img, math, svg')) add([(n as Element).getBoundingClientRect()])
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
  const tabs = Array.from(pel.querySelectorAll<HTMLElement>('.de-tabchar')).filter((t) => t.closest('.de-p, [data-tabs]') === pel)
  if (!tabs.length) return
  const stops = stopsOf(pel.dataset.tabs ?? '')
  // (a slide's tabs count from the paragraph's margin and the line they make is then aligned, as in its PDF: measured
  // with the line at the margin)
  const align = pel.classList.contains('de-p') ? undefined : pel.style.textAlign
  yield () => {
    if (align !== undefined) pel.style.textAlign = 'left'
    for (const t of tabs) {
      t.dataset.on = ''
      t.style.setProperty('--docx-gap', '0px')
    }
  }
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const px = (v: string) => parseFloat(v) || 0
  const edge = px(cs.borderLeftWidth)
  // the text margins, and the paragraph's indents inside them (px of the page, before its zoom)
  const width = pel.clientWidth
  const indL = px(cs.paddingLeft)
  const indR = px(cs.paddingRight)
  // the default tab stop of the document: the tab size of its paragraphs (a length)
  const every = /px$/.test(cs.tabSize ?? '') && px(cs.tabSize) >= 1 ? px(cs.tabSize) : DEFAULT_STOP
  // the decimal symbol of the document, where that says it: `","`
  const symbol = cs.getPropertyValue('--docx-decimal').trim().slice(1, -1) || undefined
  for (const [i, t] of tabs.entries()) {
    const box = pel.getBoundingClientRect()
    const scale = pel.offsetWidth ? box.width / pel.offsetWidth : 1
    const own = t.getBoundingClientRect()
    const x = (own.left - box.left) / (scale || 1) - edge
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

/** lays out the tabs of every paragraph under `root` whose tabs are elements (`data-tabs`: see `ParaView`) */
export function layoutTabs(root: ParentNode | null | undefined) {
  if (!root) return
  for (const pel of root.querySelectorAll<HTMLElement>('.de-p[data-tabs]')) layoutParas([pel])
}
