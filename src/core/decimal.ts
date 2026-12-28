/**
 * Where a decimal tab stop aligns `text`, what stands between the tab and the next one: at the last decimal symbol of
 * its first number that has one, never at a grouping character. -1: at the text's end. `symbol`: the document's decimal
 * symbol; where nothing says it, the number does (3,5 has one, 1,234 and 1.234.567 are grouped).
 */
export function decimalAt(text: string, symbol?: string): number {
  const marks = symbol || '.,'
  let at = -1
  for (let i = 0; i < text.length; i++) {
    if (marks.includes(text[i]) && (i + 1 === text.length || /\d/.test(text[i + 1]))) at = i
    else if (at >= 0 && !/[\d.,]/.test(text[i])) break
  }
  if (symbol || at < 0) return at
  let from = at
  while (from > 0 && /[\d.,]/.test(text[from - 1])) from--
  const before = text.slice(from, at)
  const grouped = before.includes(text[at]) || (text[at] === ',' && /^\d{1,3}$/.test(before) && /^\d{3}(?!\d)/.test(text.slice(at + 1)))
  return grouped ? -1 : at
}
