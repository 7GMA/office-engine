/** The looks of characters that no property of a font or of CSS gives by itself: the page and the PDF draw them from the same numbers. */
import { BLACK_INK, WHITE_INK } from '../color'
import type { RunStyle } from './types'

/** what an effect (w:outline, w:shadow, w:emboss, w:imprint) makes of the letters */
export interface Effect {
  /** the letters are only a line along their edges; how wide, em */
  line?: number
  /** the color of the letters in place of their own */
  ink?: string
  /** the letters once more under them: how far right and down (em), in which color */
  under?: [number, number, string][]
}

const GREY = '#808080'
const PALE = '#d0d0d0'

/** the effect of a run; undefined: plain letters (as Word, one of them: raised or sunk letters have no outline or shadow) */
export function effectOf(s: RunStyle): Effect | undefined {
  if (s.emboss || s.imprint) {
    const k = s.emboss ? 1 : -1
    // (letters of the paper's color, seen by their edges; a color of their own stays)
    return { ...(!s.color || s.color === BLACK_INK ? { ink: WHITE_INK } : {}), under: [[0.04 * k, 0.04 * k, GREY], [-0.03 * k, -0.03 * k, PALE]] }
  }
  if (!s.outline && !s.shadow) return undefined
  return { ...(s.outline ? { line: 0.03 } : {}), ...(s.shadow ? { under: [[0.07, 0.07, '#a6a6a6']] } : {}) }
}
