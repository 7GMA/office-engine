/** The numbers of a slide's auto-numbered lists: counted by the parser, and by the editor while a text is typed. */

function romanize(n: number): string {
  // a start number comes straight from the file (up to 2^31): past what Roman numerals spell, the number itself
  if (!(n > 0 && n <= 3999)) return String(n)
  const map: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
  let s = ''
  for (const [v, r] of map) while (n >= v) (s += r), (n -= v)
  return s
}

export function autoNum(type: string, n: number): string {
  const alpha = (k: number) => (k > 0 && k <= 2600 ? String.fromCharCode(97 + ((k - 1) % 26)).repeat(Math.floor((k - 1) / 26) + 1) : String(k))
  let core = String(n)
  if (type.startsWith('alphaLc')) core = alpha(n)
  else if (type.startsWith('alphaUc')) core = alpha(n).toUpperCase()
  else if (type.startsWith('romanLc')) core = romanize(n)
  else if (type.startsWith('romanUc')) core = romanize(n).toUpperCase()
  if (type.endsWith('ParenBoth')) return `(${core})`
  if (type.endsWith('ParenR')) return `${core})`
  if (type.endsWith('Period')) return `${core}.`
  if (type.endsWith('Minus')) return `- ${core} -`
  return core
}

/**
 * Counts the paragraphs of one text, in order: the call gives the number of an auto-numbered one (`auto`), and nothing
 * for any other. `plain`: it has no bullet at all, which ends the lists at its level and below. A paragraph with no
 * `text` is not counted; what it is told is the number it gets once it has some.
 */
export function listCounter() {
  const counters: (number | undefined)[] = []
  return ({ lvl, auto, plain, text }: { lvl: number; auto?: { type: string; startAt: number }; plain: boolean; text: boolean }): string | undefined => {
    if (plain) {
      for (let d = lvl; d < 9; d++) counters[d] = undefined
      return undefined
    }
    if (!auto) return undefined
    const n = (counters[lvl] ?? auto.startAt - 1) + 1
    if (text) {
      counters[lvl] = n
      for (let d = lvl + 1; d < 9; d++) counters[d] = undefined
    }
    return autoNum(auto.type, n)
  }
}
