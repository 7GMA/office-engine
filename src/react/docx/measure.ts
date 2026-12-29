/**
 * What the measure pass reads of a rendered block beyond its height: where its rows (a table) or lines (a paragraph)
 * are, so that pagination can cut it between two of them.
 */
import type { Table } from '../../core/docx/types'
import { headerRows } from '../../core/docx/structure'
import type { Lines } from './paginate'

/** the height of the element `scaleIn` reads (px) */
const PROBE = 1000
export const PROBE_CSS = { width: 1, height: PROBE }

/**
 * How large the blocks to measure are drawn, by an element among them of a known height (`PROBE_CSS`): 1, unless the
 * host shows the viewer scaled or zoomed. 0: they are not drawn (hidden), nothing can be measured.
 */
export function scaleIn(probe: Element | null): number {
  const k = probe ? probe.getBoundingClientRect().height / PROBE : 0
  // (a browser zoomed by 110 % says 1,000.00006)
  return Math.abs(k - 1) < 1e-4 ? 1 : k
}

/** a length read on screen, drawn `k` times as large, in the px it was laid out with (whole 64ths, as a browser lays out) */
export const unscaled = (v: number, k: number) => (k === 1 ? v : Math.round((v / k) * 64) / 64)

/**
 * The rows [from, to) of a top-level table, rendered alone in `el` (its block): their tops and the bottom of the last,
 * the leading header rows, and the row boundaries a merged cell spans when what it holds would not fit above them.
 * `keep` counts rows from the first of the table. `k`: how large it is drawn (see `scaleIn`), here and below.
 */
export function tableLines(el: HTMLElement, t: Table, from = 0, to = t.rows.length, k = 1): Lines | undefined {
  const trs = Array.from(el.querySelector('table')?.tBodies[0]?.rows ?? [])
  if (!trs.length || trs.length !== to - from) return undefined
  const top = el.getBoundingClientRect().top
  const rects = trs.map((tr) => tr.getBoundingClientRect())
  // (a hidden row has no place: it is where the row before it ends)
  let end = 0
  const ys = rects.map((r, i) => (trs[i].hidden ? end : ((end = unscaled(r.bottom - top, k)), unscaled(r.top - top, k))))
  ys.push(end)
  const head = headerRows(t.rows)
  const keep = new Set<number>()
  trs.forEach((tr, r) => {
    for (const td of Array.from(tr.cells)) {
      if (td.rowSpan <= 1) continue
      // a merged cell going on on the next page keeps what it holds above the break
      const kids = td.children
      const cs = getComputedStyle(td)
      let need = parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom)
      if (kids.length) need += unscaled(kids[kids.length - 1].getBoundingClientRect().bottom - kids[0].getBoundingClientRect().top, k)
      for (let b = r + 1; b < Math.min(r + td.rowSpan, trs.length); b++) if (ys[b] - ys[r] < need - 0.5) keep.add(from + b)
    }
  })
  return { ys, head: head < t.rows.length ? head : 0, keep: keep.size ? [...keep] : undefined }
}

/** what a top-level table's rows were last measured from, and in (`lines` carries over to the edited table) */
export interface MeasuredTable {
  table: Table
  width: number
  /** which fonts had arrived */
  fonts: number
  height: number
}

/**
 * The rows of `now` that have to be measured again after it was `was`, as [a, b): those that are not the same objects,
 * with the rows a merged cell joins them to. a === b: none. Undefined: all of it — other columns, other rows, so many
 * of them changed that measuring them alone saves nothing, or columns whose widths the first row gives.
 */
export function changedRows(was: Table, now: Table): [number, number] | undefined {
  const n = now.rows.length
  if (was === now) return [0, 0]
  if (was.rows.length !== n || was.align !== now.align || was.indL !== now.indL || was.cols.length !== now.cols.length || was.cols.some((w, i) => w !== now.cols[i])) return undefined
  let a = 0
  while (a < n && was.rows[a] === now.rows[a]) a++
  if (a === n) return [0, 0]
  let b = n
  while (was.rows[b - 1] === now.rows[b - 1]) b--
  // (a fixed layout takes a column without a width from the cells of the first row, which is not the first measured)
  if (now.cols.some((w) => !w) || now.rows.some((r) => r.cells.reduce((s, c) => s + c.colSpan, 0) > now.cols.length)) return undefined
  // (a cell of a row above that reaches into them, or of one of them that reaches below: as it is, or as it was)
  for (const t of [was, now]) {
    let end = 0
    let start = 0
    for (let r = 0; r < n; r++) {
      if (r >= end) start = r
      for (const c of t.rows[r].cells) end = Math.max(end, r + c.rowSpan)
      if (r + 1 < end) continue
      // rows [start, r] are joined
      if (start < a && r >= a) a = start
      if (start < b && r >= b - 1) b = r + 1
    }
  }
  return b - a > Math.max(20, n / 2) ? undefined : [a, b]
}

/**
 * The lines of a table of which the rows [a, b) were measured again, `part`, with a row before and after them when
 * there is one (borders are shared between rows), and its height. The other rows keep their heights.
 */
export function joinRows(old: Lines, height: number, part: { lines: Lines; height: number }, a: number, b: number): { l: Lines; h: number } {
  const n = old.ys.length - 1
  const from = Math.max(0, a - 1)
  const at = (k: number) => part.lines.ys[k - from]
  const top = a ? old.ys[a] - at(a) : 0
  const ys = old.ys.slice(0, a)
  for (let k = a; k <= b; k++) ys.push(at(k) + top)
  const delta = ys[b] - old.ys[b]
  for (let k = b + 1; k <= n; k++) ys.push(old.ys[k] + delta)
  // (under the last row, its border: measured with it, or as it was)
  const h = ys[n] + (b === n ? part.height - at(n) : height - old.ys[n])
  const keep = [...(old.keep ?? []).filter((k) => k <= a || k >= b), ...(part.lines.keep ?? []).filter((k) => k > a && k < b)]
  return { l: { ys, head: part.lines.head, keep: keep.length ? keep : undefined }, h }
}

/**
 * The one range measuring uses. Every live Range is updated by the browser on each DOM removal: one per paragraph
 * measured, waiting for the garbage collector, would make removing the measured blocks slower and slower.
 */
let shared: Range | null = null
const theRange = () => (shared ??= document.createRange())

/** inline boxes measured as a whole (pictures, text boxes, list markers), not by the text inside them */
const ATOMIC = 'img, .de-pic, .de-rule, .de-tbox, .de-ddgm, .de-ph, .de-img-missing, .de-away, .de-marker-box'

/**
 * The lines of a rendered paragraph (`el`: its box): the top of the first, the boundary between each two, the bottom
 * of the last, from the top of the box (px). The text boxes are read in order: one whose middle is below the bottom of
 * the line so far starts the next line; two lines meet halfway between the bottom of the one and the top of the other.
 */
export function paraLines(el: HTMLElement, k = 1): Lines {
  const box = el.getBoundingClientRect()
  const cs = getComputedStyle(el)
  const top = parseFloat(cs.paddingTop) + parseFloat(cs.borderTopWidth)
  const bottom = unscaled(box.height, k) - parseFloat(cs.paddingBottom) - parseFloat(cs.borderBottomWidth)
  const lines: { t: number; b: number }[] = []
  const add = (r: DOMRect) => {
    if (!r.height) return
    const t = unscaled(r.top - box.top, k)
    const b = unscaled(r.bottom - box.top, k)
    const cur = lines[lines.length - 1]
    if (cur && (t + b) / 2 <= cur.b) {
      cur.t = Math.min(cur.t, t)
      cur.b = Math.max(cur.b, b)
    } else lines.push({ t, b })
  }
  const range = theRange()
  const walk = (n: Node) => {
    for (let c = n.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3) {
        range.selectNodeContents(c)
        for (const r of range.getClientRects()) add(r)
      } else if (c.nodeType === 1) {
        // (a shape over or behind the text is on no line)
        if ((c as Element).matches('.de-float')) continue
        if ((c as Element).matches(ATOMIC)) add((c as Element).getBoundingClientRect())
        else walk(c)
      }
    }
  }
  walk(el)
  const ys = [top]
  for (let i = 1; i < lines.length; i++) {
    const y = (lines[i - 1].b + lines[i].t) / 2
    // lines that overlap that much are taken as one
    if (y > ys[ys.length - 1] + 0.5 && y < bottom - 0.5) ys.push(y)
  }
  ys.push(Math.max(bottom, top))
  return { ys }
}

/**
 * Where each line of a rendered paragraph starts (offsets in the paragraph; `ys` from `paraLines`): for each boundary,
 * the first character whose middle is below it (a binary search). Undefined when the characters cannot be told apart
 * that way. `from`: the paragraph is rendered from that character on.
 */
export function lineStarts(el: HTMLElement, ys: number[], from = 0, k = 1): number[] | undefined {
  const top = el.getBoundingClientRect().top
  // the paragraph's runs, each one element: an object, a tab laid out to its stop, or a text node
  const runs: { o: number; n: number; el: HTMLElement; text?: Text }[] = []
  for (const sp of el.querySelectorAll<HTMLElement>(':scope > [data-o], :scope > a > [data-o]')) {
    if (sp.hasAttribute('data-empty')) continue
    let o = Number(sp.dataset.o)
    if (sp.hasAttribute('data-obj')) {
      runs.push({ o, n: 1, el: sp })
      continue
    }
    for (let c = sp.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3) {
        if ((c as Text).length) runs.push({ o, n: (c as Text).length, el: sp, text: c as Text })
      }
      // (the tab has no width of its own: it is where the gap before it is)
      else if (c.nodeType === 1 && (c as Element).classList.contains('de-tabchar') && c.textContent === '\t') runs.push({ o, n: 1, el: c as HTMLElement })
      else return undefined
      o += c.textContent!.length
    }
  }
  if (!runs.length) return undefined
  const len = runs[runs.length - 1].o + runs[runs.length - 1].n
  const end = runs[runs.length - 1].text?.data
  const broken = !!end?.endsWith('\n')
  const range = theRange()
  const runAt = (o: number) => {
    let lo = 0
    let hi = runs.length - 1
    while (lo < hi) {
      const m = (lo + hi + 1) >> 1
      if (runs[m].o <= o) lo = m
      else hi = m - 1
    }
    return runs[lo]
  }
  /** the middle of the character at `o`, from the top of the paragraph */
  const mid = (o: number) => {
    const r = runAt(o)
    let rect: DOMRect
    if (!r.text) rect = r.el.getBoundingClientRect()
    else {
      let i = Math.min(o - r.o, r.n - 1)
      // the second half of a surrogate pair is where the first is
      if (i > 0 && (r.text.data.charCodeAt(i) & 0xfc00) === 0xdc00) i--
      range.setStart(r.text, i)
      range.setEnd(r.text, i + 1)
      rect = range.getBoundingClientRect()
    }
    return unscaled((rect.top + rect.bottom) / 2 - top, k)
  }
  const at = [from]
  for (let k = 1; k < ys.length - 1; k++) {
    let lo = at[k - 1] + 1
    let hi = len
    while (lo < hi) {
      const m = (lo + hi) >> 1
      if (mid(m) > ys[k]) hi = m
      else lo = m + 1
    }
    // a line break belongs to the line it ends
    const r = lo < len ? runAt(lo) : undefined
    if (r?.text && r.text.data[lo - r.o] === '\n') lo++
    // (nothing but the empty line after the break that ends the paragraph)
    if (lo >= len && !(k === ys.length - 2 && broken)) return undefined
    at.push(lo)
  }
  return at
}
