/**
 * The borders of paragraphs: which paragraphs are one box, and how far from the text its lines are. One rule for the
 * pages of a PDF and for the pages on screen. Lengths are pt.
 */
import type { Block, Border, ParaStyle } from './types'

const same = (a?: Border, b?: Border) => (!a && !b) || (!!a && !!b && a.w === b.w && a.style === b.style && a.color === b.color && a.space === b.space)

export const bordered = (s: ParaStyle): boolean => !!(s.bTop || s.bBottom || s.bLeft || s.bRight || s.bBetween)

/** two paragraphs one below the other are one bordered box: the same borders and indents */
export function joined(a: ParaStyle, b: ParaStyle): boolean {
  if (!bordered(a)) return false
  return same(a.bTop, b.bTop) && same(a.bBottom, b.bBottom) && same(a.bLeft, b.bLeft) && same(a.bRight, b.bRight) && same(a.bBetween, b.bBetween) && (a.indL ?? 0) === (b.indL ?? 0) && (a.indR ?? 0) === (b.indR ?? 0)
}

/** the same of two blocks */
export const joins = (a?: Block, b?: Block): boolean => a?.t === 'p' && b?.t === 'p' && joined(a.ps, b.ps)

/** a border and its distance from the text (w:space) */
const edge = (b: Border | undefined) => (b ? b.w + (b.space ?? 0) : 0)

/**
 * The room the borders take between the text and the space before and after the paragraph: the line and its distance, or
 * inside a box nothing, but for the line between its paragraphs, which is the top line of the lower one.
 */
export const borderRoom = (s: ParaStyle, joinTop: boolean, joinBottom: boolean) => ({
  top: edge(joinTop ? s.bBetween : s.bTop),
  bottom: joinBottom ? (s.bBetween?.space ?? 0) : edge(s.bBottom),
})

/** pt past the indents on the left (0 or less) and on the right (0 or more) */
export interface Hang {
  l: number
  r: number
}

/** how far a first line hangs out past the indents (a list marker is in the box too) */
export function hangOf(s: ParaStyle, hang: Hang): Hang {
  const out = Math.min(0, s.indFirst ?? 0)
  return s.bidi ? { l: hang.l, r: Math.max(hang.r, -out) } : { l: Math.min(hang.l, out), r: hang.r }
}

/** how a paragraph stands in its box */
export interface Framed {
  joinTop: boolean
  joinBottom: boolean
  hang: Hang
}

/** (a box of more paragraphs than this: its edges look at those near the one drawn only) */
const FAR = 500

/** How blocks[i] stands in its box; undefined without borders. */
export function framed(blocks: readonly Block[], i: number): Framed | undefined {
  const p = blocks[i]
  if (p?.t !== 'p' || !bordered(p.ps)) return undefined
  const next = (k: number) => joins(blocks[k], blocks[k + 1])
  let hang = hangOf(p.ps, { l: 0, r: 0 })
  const look = (k: number) => {
    const q = blocks[k]
    if (q.t === 'p') hang = hangOf(q.ps, hang)
  }
  for (let k = i; i - k < FAR && next(k - 1); k--) look(k - 1)
  for (let k = i; k - i < FAR && next(k); k++) look(k + 1)
  return { joinTop: next(i - 1), joinBottom: next(i), hang }
}
