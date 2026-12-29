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

/** letters this many times as wide as they are high at the most and at the least (w:w: 1 to 600 %) */
export const widthOf = (v: string | undefined): number | undefined => {
  const n = parseFloat(v ?? '')
  return n >= 1 && n <= 600 ? n / 100 : undefined
}

/** the text has right-to-left letters: such text keeps the width of its letters (its words could not be set wider one by one) */
export const hasRtl = (text: string) => /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u.test(text)
