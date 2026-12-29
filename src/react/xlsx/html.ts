import { parseTsv, tsvCell } from '../../core/xlsx/clip'

/** the attribute of the HTML a copy puts on the clipboard: which copy it is */
const COPY = 'data-office-engine-copy'
/** past this many cells a copy writes no table: it is told by its text */
const HTML_CELLS = 20_000

/** an id no other copy has, of this viewer or another */
export const newCopyId = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`

/** HTML that shows nothing and says which copy is on its way: put on the clipboard while its cells are being read */
export const copyMark = (id: string) => `<span ${COPY}="${id}"></span>`

/**
 * The HTML that goes on the clipboard with the text of copied cells: the cells as a table (one cell as plain words),
 * marked with the id of the copy. Null: nothing to write, or too many cells for a table.
 */
export function copyHtml(id: string, text: string): string | null {
  if (!text) return null
  // (counted before the text is read cell by cell: a column of a million cells is not)
  for (let i = 0, n = 1; i < text.length; i++) if ((text[i] === '\t' || text[i] === '\n') && ++n > HTML_CELLS) return null
  const rows = parseTsv(text)
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r\n?|\n/g, '<br style="mso-data-placement:same-cell">')
  if (rows.length === 1 && rows[0].length === 1) return `<meta charset="utf-8"><span ${COPY}="${id}" style="white-space:pre-wrap">${esc(rows[0][0])}</span>`
  const body = rows.map((r) => `<tr>${r.map((v) => `<td style="white-space:pre-wrap">${esc(v)}</td>`).join('')}</tr>`).join('')
  return `<meta charset="utf-8"><table ${COPY}="${id}"><tbody>${body}</tbody></table>`
}

/** the copy the HTML of a clipboard is marked with */
export const copyIdOf = (html: string) => new RegExp(`${COPY}="([a-z0-9-]+)"`).exec(html)?.[1]

/** the last copy of this viewer, as far as telling it on the clipboard goes */
export interface CopyOnClipboard {
  id: string
  /** what went to the clipboard as text; null until the cells are read */
  text: string | null
  /** its id went there too, where a paste can count on finding it */
  marked: boolean
}

/**
 * Whether the clipboard still holds this copy. By the id where there is one: another id is another copy. Without one:
 * not, when the copy put it there and the HTML of the clipboard could be looked at (`html` undefined: it could not,
 * only the text was read); else by the text.
 */
export function holdsCopy(copy: CopyOnClipboard, text: string, html: string | undefined): boolean {
  const id = html ? copyIdOf(html) : undefined
  if (id) return id === copy.id
  if (copy.marked && html !== undefined) return false
  const norm = (t: string) => t.replace(/\r\n?/g, '\n').replace(/\n$/, '')
  return copy.text !== null && norm(text) === norm(copy.text)
}

/**
 * Puts the text of a copy and its HTML on the clipboard, outside a copy event. A browser that takes no HTML from a
 * page gets the text alone.
 */
export async function writeCopy(text: string, id: string): Promise<void> {
  const html = copyHtml(id, text)
  if (html && typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
    try {
      return await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })])
    } catch {
      // (refused or not supported: the text alone, which says why if that is refused too)
    }
  }
  await navigator.clipboard.writeText(text)
}

/** the text and the HTML of the clipboard, asked for outside a paste event (undefined: the browser gives the text only) */
export async function readClipboard(): Promise<{ text: string; html: string | undefined }> {
  const clipboard = navigator.clipboard
  if (clipboard.read) {
    try {
      const items = await clipboard.read()
      const of = async (type: string) => {
        const item = items.find((x) => x.types.includes(type))
        return item ? (await item.getType(type)).text() : ''
      }
      return { text: await of('text/plain'), html: await of('text/html') }
    } catch (e) {
      if ((e as Error).name === 'NotAllowedError') throw e
    }
  }
  return { text: await clipboard.readText(), html: undefined }
}

/** the elements that stand on lines of their own */
const BLOCKS = new Set(
  'ADDRESS ARTICLE ASIDE BLOCKQUOTE CAPTION CENTER DD DETAILS DIALOG DIV DL DT FIELDSET FIGCAPTION FIGURE FOOTER FORM H1 H2 H3 H4 H5 H6 HEADER HR LEGEND LI MAIN MENU NAV OL P PRE SECTION SUMMARY TABLE TR UL'.split(' '),
)

/** whether the line breaks written in a text count there (`<pre>`, `white-space: pre-wrap`): elsewhere they are spaces */
function keepsBreaks(text: Node): boolean {
  const by = text.parentElement?.closest<HTMLElement>('pre, textarea, [style*="white-space" i]')
  if (!by) return false
  const how = by.style.whiteSpace
  return how ? /^(pre|break-spaces)/.test(how) : by.matches('pre, textarea')
}

/**
 * The lines of text in an element: one for each block in it (a paragraph, an item of a list), more where it has
 * `<br>`. An empty line is one only where something stands on it (`<p><br></p>`, `<p>&nbsp;</p>`), and none at the ends.
 */
function linesIn(el: Element): string[] {
  const lines: string[] = []
  let line = ''
  const end = () => {
    lines.push(line.replace(/[ \t\r\f\u00a0]+/g, ' ').trim())
    line = ''
  }
  // (what is only the white space between two blocks is no line)
  const edge = (n: Node) => {
    if (!BLOCKS.has(n.nodeName)) return
    if (/[^ \t\r\n\f]/.test(line)) end()
    else line = ''
  }
  // (step by step, not by a call for each level: the depth is the page's)
  let n: Node = el
  walk: for (;;) {
    let into: Node | null = null
    if (n.nodeType === 3) {
      const text = n.nodeValue ?? ''
      if (!text.includes('\n')) line += text
      else if (!keepsBreaks(n)) line += text.replace(/\n/g, ' ')
      else
        text.split('\n').forEach((part, i) => {
          if (i) end()
          line += part
        })
    } else if (n.nodeName === 'BR') end()
    else if (n.nodeName !== 'STYLE' && n.nodeName !== 'SCRIPT') {
      if (n !== el) edge(n)
      // (the cells of a table in a cell are words apart)
      if (n !== el && (n.nodeName === 'TD' || n.nodeName === 'TH')) line += ' '
      into = n.firstChild
    }
    if (into) {
      n = into
      continue
    }
    // (its end, and that of all it is the last of)
    while (n !== el) {
      edge(n)
      if (n.nextSibling) {
        n = n.nextSibling
        continue walk
      }
      n = n.parentNode!
    }
    break
  }
  end()
  let [from, to] = [0, lines.length]
  while (from < to && !lines[from]) from++
  while (to > from && !lines[to - 1]) to--
  return lines.slice(from, to)
}

/** the first table of an HTML clipboard as tab separated text (the page's lines when it has none, each a row) */
export function htmlToTsv(html: string): string {
  // an inert document: nothing in it runs or loads
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!table) return linesIn(doc.body).map(tsvCell).join('\n')
  const lines: string[] = []
  /** rows below the one being read that a cell above still covers, by column */
  const covered: number[] = []
  for (const tr of Array.from(table.rows)) {
    const vals: string[] = []
    // (a cell over several rows keeps its column in those below: without this the cells after it stood a column left)
    const under = () => {
      while (covered[vals.length] > 0) {
        covered[vals.length]--
        vals.push('')
      }
    }
    for (const td of Array.from(tr.cells)) {
      under()
      const at = vals.length
      const across = Math.min(100, td.colSpan || 1)
      vals.push(tsvCell(linesIn(td).join('\n')))
      for (let i = 1; i < across; i++) vals.push('')
      const down = Math.min(10_000, td.rowSpan || 1)
      if (down > 1) for (let i = 0; i < across; i++) covered[at + i] = down - 1
    }
    under()
    lines.push(vals.join('\t'))
  }
  return lines.join('\n')
}
