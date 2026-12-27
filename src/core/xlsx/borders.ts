/**
 * Which border is drawn on an edge between two places, for the grid (`XlsxView`) and the printed pages (`draw.ts`)
 * alike. Each cell's format has its own four sides, and the edge two cells share is one line, not one for each.
 */
import type { Merge } from './types'

export type Side = 'borderTop' | 'borderBottom' | 'borderLeft' | 'borderRight'

/** a side as `styles.ts` writes it (`1px solid #000`) */
export interface BorderLine {
  w: number
  style: string
  color: string
}

export function parseBorder(v: string | number | undefined): BorderLine | undefined {
  if (typeof v !== 'string') return undefined
  // (a sheet has a handful of borders, each asked for by every cell that has it and by its neighbours)
  if (PARSED.has(v)) return PARSED.get(v)
  const m = /^([\d.]+)px (solid|dashed|dotted|double) (.+)$/.exec(v.trim())
  const out = m ? { w: Number(m[1]), style: m[2], color: m[3] } : undefined
  if (PARSED.size >= 4096) PARSED.clear()
  PARSED.set(v, out)
  return out
}
const PARSED = new Map<string, BorderLine | undefined>()

/** how heavy a border is, for the one an edge shows: its width first, then double over single, solid over dashed over dotted */
const strength = (b: BorderLine) => b.w * 4 + (b.style === 'double' ? 3 : b.style === 'solid' ? 2 : b.style === 'dashed' ? 1 : 0)

/**
 * The border drawn on an edge two places share, seen from one of them: its own when it wins, else none. The heavier one
 * wins, the right or lower place's when they weigh the same. `first`: the place is left of / above the edge.
 */
export function sharedBorder(mine: BorderLine | undefined, other: BorderLine | undefined, first: boolean): BorderLine | undefined {
  if (!mine || !other) return mine
  const d = strength(mine) - strength(other)
  return d > 0 || (d === 0 && !first) ? mine : undefined
}

/** the one line of the edge between the place left of / above it (`a`) and the one right of / below it (`b`) */
export const edgeBorder = (a: BorderLine | undefined, b: BorderLine | undefined): BorderLine | undefined => (a && b ? sharedBorder(a, b, true) ?? b : (a ?? b))

/**
 * The border a place gives to one side: its own (`own`), and for the edge of a merged cell (`m`) the first cell's where
 * it has none. A side inside a merged cell gives nothing.
 */
export function givenBorder(r: number, c: number, side: Side, m: Merge | undefined, own: (r: number, c: number, side: Side) => BorderLine | undefined): BorderLine | undefined {
  if (!m) return own(r, c, side)
  const outward = side === 'borderLeft' ? c === m.c0 : side === 'borderRight' ? c === m.c1 : side === 'borderTop' ? r === m.r0 : r === m.r1
  return outward ? (own(r, c, side) ?? own(m.r0, m.c0, side)) : undefined
}
