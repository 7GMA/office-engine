/** Whether the first row of a list is its header, going by what its columns hold (a CSV, and many a sheet, says it nowhere). */

/** texts that stand for a value that is not known: they say nothing of their column */
const UNKNOWN = /^(?:[-–—.?/\s]*|n\/?a|null|none|nil)$/i
/** a date, a time, an amount, a phone number, a code of digits: digits, and what stands between and around them */
const DIGITS = /^[+\-(#'\p{Sc}\s]*\d[\d\s.,:/()+\-]*[%\p{Sc}]?$/u
/** a date with the name of its month: 2 May 2026, 02-May-26, May 2, 2026 */
const NAMED_DATE = /^(?:\d{1,2}\.?[\s\-/]+\p{L}{3,}\.?[\s\-/,]+\d{2,4}|\p{L}{3,}\.?\s+\d{1,2},?\s+\d{4})$/u
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/

export type TextKind = 'digits' | 'date' | 'mail'

/** what a text is when it is not just words */
export function textKind(text: string): TextKind | undefined {
  const t = text.trim()
  // (longer than any of these: not looked through)
  if (!t || t.length > 80) return undefined
  return DIGITS.test(t) ? 'digits' : NAMED_DATE.test(t) ? 'date' : EMAIL.test(t) ? 'mail' : undefined
}

/**
 * Whether `head` names a column whose cells below are `texts` (from the top; '' for an empty one): it is words, and they
 * are, all that say something and two at least, of one kind.
 */
export function namesColumn(head: string, texts: Iterable<string>): boolean {
  if (UNKNOWN.test(head.trim()) || textKind(head) || !/\p{L}/u.test(head)) return false
  let kind: TextKind | undefined
  let n = 0
  for (const text of texts) {
    if (UNKNOWN.test(text.trim())) continue
    const k = textKind(text)
    if (!k || (kind && k !== kind)) return false
    kind = k
    n++
  }
  return n > 1
}
