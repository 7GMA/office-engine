/** the characters that change the direction text is shown in: marks, embeddings, overrides and isolates */
const DIRECTION = /[\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/g

/**
 * A name from a file, as it is shown and saved. Direction controls can show a name as another one (its extension moved
 * to the middle), so they are taken out rather than isolated: an isolate would not stop an override inside the name, and
 * a saved file must not carry them. Arabic and Hebrew letters keep their own direction without them.
 */
export const cleanName = (name: string) => name.replace(DIRECTION, '')

export const extOf = (name?: string) => /\.([^./\\]+)$/.exec(name ?? '')?.[1].toLowerCase() ?? ''

/** the name of the file inside a gzip-compressed one: x.svgz → x.svg, x.csv.gz → x.csv; null for other names */
export function unpackedName(name = ''): string | null {
  const ext = extOf(name)
  return ext === 'svgz' ? name.slice(0, -1) : ext === 'gz' ? name.slice(0, -3) : null
}

/**
 * A file's name without its extension, as its sheet is called (x.csv.gz → x). An extension begins with a letter: what
 * follows the last point of `Sales 25.12.2026` is a year.
 */
export const fileBase = (name = '') => (unpackedName(name) ?? name).replace(/\.[a-z][^./\\\s]*$/i, '')

/**
 * A name a sheet can have: at most 31 characters, none of \ / ? * [ ] : and no control character, and no apostrophe at
 * either end (Excel refuses those; a name ending with one cannot be quoted in a formula, and other programs drop the
 * sheet). A file named so, a rename and a new sheet all go through here. An emoji is not cut in half.
 */
export function sheetName(raw: string): string {
  return raw.trim().slice(0, 31).replace(/[\ud800-\udbff]$/, '').replace(/[\\/?*[\]:\u0000-\u001f]/g, '_').replace(/^'|'$/g, '_').trim()
}
