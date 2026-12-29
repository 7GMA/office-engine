/**
 * Where the text of a shape stands, and the size a shape needs for its text: for the box as it is now, on screen, in a
 * PDF, while it is typed and when the shape is sized to it. The text rectangle depends on the size of the box and the
 * box of a shape that grows to its text on the rectangle, so the size is solved for, not worked out in one step.
 */
import { textMargins, type Adj, type GeomDef } from './geometry'

/** how far in from the box's left, top, right and bottom the text stands, before its own insets (px) */
export type Margins = [number, number, number, number]

/** what of a shape of a slide's model says where its text stands */
export interface Framed {
  geom: string
  adj?: Adj
  /** a custom geometry's definition, where it states a text rectangle */
  frame?: GeomDef
  box: { w: number; h: number; flipH?: boolean; flipV?: boolean }
}

/**
 * The margins of the text rectangle of `shape` at `w` × `h`; undefined where its text has the whole box. A flip mirrors
 * the rectangle with the outline and not the text, which a vertical one turns round: either flip alone swaps the sides.
 */
export function frameOfText(shape: Framed, w = shape.box.w, h = shape.box.h): Margins | undefined {
  const def = shape.geom === 'custom' ? shape.frame : shape.geom
  const m = def ? textMargins(def, w, h, shape.adj) : undefined
  return m && (!shape.box.flipH !== !shape.box.flipV ? [m[2], m[1], m[0], m[3]] : m)
}

/** no box is made larger than this (px) */
const MAX_SIDE = 1e6

/** the least side whose text rectangle has `need` of it (`inner`: the rectangle's side of a box's side, never more) */
function sideFor(need: number, inner: (v: number) => number): number | undefined {
  if (!(need > 0 && need < MAX_SIDE)) return undefined
  if (inner(need) >= need - 0.01) return need
  let lo = need
  let hi = need * 2
  while (inner(hi) < need) {
    if (hi >= MAX_SIDE) return undefined
    hi *= 2
  }
  for (let i = 0; i < 50 && hi - lo > 0.01; i++) {
    const mid = (lo + hi) / 2
    if (inner(mid) < need) lo = mid
    else hi = mid
  }
  return hi
}

/** the height of a box `w` wide whose text rectangle is `need` high */
export function heightFor(shape: Framed, w: number, need: number): number | undefined {
  return sideFor(need, (h) => ((m) => (m ? h - m[1] - m[3] : h))(frameOfText(shape, w, h)))
}

/** the width of a box `h` high whose text rectangle is `need` wide */
export function widthFor(shape: Framed, h: number, need: number): number | undefined {
  return sideFor(need, (w) => ((m) => (m ? w - m[0] - m[2] : w))(frameOfText(shape, w, h)))
}
