/**
 * Plain formats opened as Office files: CSV / TSV become a workbook, text / Markdown / HTML a document, an SVG file
 * and Mermaid / PlantUML / Graphviz diagrams a document with the picture (Markdown code blocks in those languages
 * are drawn too), a source file (code) a document of its code, shown as code. A gzip-compressed plain file (.svgz,
 * .csv.gz) is unpacked first.
 * Used by the engine (a source that is not an Office package) and by File → Open.
 */
import { cleanAddress, cleanAlt, awayWords, webAddress } from './docx/away'
import { detectSeparator, parasToDocx, parseCsv, rowsToXlsx, sheetsToXlsx, textToParas, type ImportPara, type ImportRun } from './convert'
import { DIAGRAM_EXT, DIAGRAM_NAME, FENCE_LANG, renderDiagrams, sniffDiagram, type DiagramLang } from './diagram'
import { decodeEntities, htmlToParas, htmlToSheets } from './html'
import { BlobSource, type ByteSource } from './source'
import { isSvg, svgImage } from './svgfile'
import { dict } from './dict'
import { readText } from './textfile'
import { utf8Stats } from './encoding'
import { describeBinary, isZip, unreadText } from './filetype'
import { CODE_EXT, CODE_MIME, languageOfName, MORE_CODE_EXT } from './syntax'
import { nextMatch, removeEnclosed } from './scan'
import { dataPicture, importParas } from './htmlimport'
import { endOfText, heldText } from './markdown/control'
import { BOLD, CODE, ITALIC, STRIKE, unitsOfSource, type Run, type SourceUnit, type SourceUnits } from './markdown/held'

export type PlainFormat = 'csv' | 'tsv' | 'text' | 'markdown' | 'html' | 'svg' | DiagramLang | 'code'

export const PLAIN_EXT: Record<string, PlainFormat> = dict({
  ...Object.fromEntries(Object.keys(CODE_EXT).map((e) => [e, 'code' as const])),
  csv: 'csv',
  tsv: 'tsv',
  tab: 'tsv',
  txt: 'text',
  text: 'text',
  log: 'text',
  md: 'markdown',
  markdown: 'markdown',
  html: 'html',
  htm: 'html',
  xhtml: 'html',
  svg: 'svg',
  svgz: 'svg',
  ...DIAGRAM_EXT,
})

/**
 * Names of the old Word / Excel files that are often something else: a web page or a table saved as .doc / .xls (accounting
 * software, "Save as Web Page"), plain text exported as .rtf. Their bytes decide; the other package names are always read as packages, so an error
 * page served for a missing .docx still fails.
 */
const SNIFFED_EXT = new Set(['doc', 'rtf', 'xls', 'xlt'])

const EXCEL_MIME = new Set([
  'application/vnd.ms-excel',
  'application/msexcel',
  'application/x-msexcel',
  'application/x-ms-excel',
  'application/x-excel',
  'application/xls',
  'application/x-xls',
])

const isExcelMime = (type?: string) => EXCEL_MIME.has((type ?? '').split(';')[0].trim().toLowerCase())

/** True when an HTML file is meant to open as an Excel workbook (web "Export to Excel" as .xls/.xlt or Excel MIME). */
export function isExcelHtml(name?: string, type?: string): boolean {
  const ext = extOf(name)
  if (ext === 'xls' || ext === 'xlt') return true
  return !PLAIN_EXT[ext] && !PACKAGE_EXT.has(ext) && isExcelMime(type)
}

/** packages (Office, iWork, OpenDocument, Visio), the legacy binary formats and RTF: never read as text */
const PACKAGE_EXT = new Set([
  'docx', 'dotx', 'docm', 'dotm', 'xlsx', 'xltx', 'xlsm', 'xltm', 'pptx', 'potx', 'pptm', 'potm', 'ppsx', 'ppsm',
  // (.dot is also Graphviz: a Word 97 template is told apart by its bytes)
  'pages', 'key', 'numbers', 'doc', 'xls', 'xlt', 'ppt', 'pot', 'pps', 'rtf',
  'odt', 'ott', 'fodt', 'ods', 'ots', 'fods', 'odp', 'otp', 'fodp',
  'vsdx', 'vsdm', 'vstx', 'vstm', 'vssx', 'vssm',
])

const MIME: Record<string, PlainFormat> = dict({
  ...Object.fromEntries(Object.keys(CODE_MIME).map((m) => [m, 'code' as const])),
  'text/csv': 'csv',
  'application/csv': 'csv',
  'text/comma-separated-values': 'csv',
  'text/tab-separated-values': 'tsv',
  'text/plain': 'text',
  'text/markdown': 'markdown',
  'text/x-markdown': 'markdown',
  'text/html': 'html',
  'application/xhtml+xml': 'html',
  'image/svg+xml': 'svg',
  'text/vnd.graphviz': 'graphviz',
  'text/x-mermaid': 'mermaid',
  'text/vnd.mermaid': 'mermaid',
  'text/x-plantuml': 'plantuml',
})

/** formats whose text is kept to be shown: next to the document (and edited there), or (code) as the view itself */
export const HAS_SOURCE = new Set<PlainFormat>(['markdown', 'html', 'svg', 'mermaid', 'plantuml', 'graphviz', 'code'])

/** a file name extension and MIME type for each plain format (sources saved from the editor) */
export const PLAIN_FILE: Record<PlainFormat, { ext: string; mime: string }> = {
  csv: { ext: 'csv', mime: 'text/csv' },
  tsv: { ext: 'tsv', mime: 'text/tab-separated-values' },
  text: { ext: 'txt', mime: 'text/plain' },
  markdown: { ext: 'md', mime: 'text/markdown' },
  html: { ext: 'html', mime: 'text/html' },
  svg: { ext: 'svg', mime: 'image/svg+xml' },
  mermaid: { ext: 'mmd', mime: 'text/plain' },
  plantuml: { ext: 'puml', mime: 'text/plain' },
  graphviz: { ext: 'dot', mime: 'text/vnd.graphviz' },
  // (a source file keeps its own name)
  code: { ext: 'txt', mime: 'text/plain' },
}

/** what a plain format opens as */
export const PLAIN_KIND: Record<PlainFormat, 'xlsx' | 'docx'> = {
  csv: 'xlsx',
  tsv: 'xlsx',
  text: 'docx',
  markdown: 'docx',
  html: 'docx',
  svg: 'docx',
  mermaid: 'docx',
  plantuml: 'docx',
  graphviz: 'docx',
  code: 'docx',
}

export const extOf = (name?: string) => /\.([^./\\]+)$/.exec(name ?? '')?.[1].toLowerCase() ?? ''

/** the name of the file inside a gzip-compressed one: x.svgz → x.svg, x.csv.gz → x.csv; null for other names */
export function unpackedName(name = ''): string | null {
  const ext = extOf(name)
  return ext === 'svgz' ? name.slice(0, -1) : ext === 'gz' ? name.slice(0, -3) : null
}

/** gzip's magic bytes */
export const isGzip = (b: Uint8Array) => b[0] === 0x1f && b[1] === 0x8b

/**
 * A gzip-compressed source (.svgz, .csv.gz) unpacked whole into memory (native DecompressionStream); any other source
 * as it is. Past `limit` unpacked bytes it fails.
 */
export async function ungzipped(source: ByteSource, limit = Infinity): Promise<ByteSource> {
  if (!isGzip(await source.read(0, 2))) return source
  const packed = new Blob([(await source.read(0, source.size)) as BlobPart])
  let total = 0
  const unpacked = packed
    .stream()
    .pipeThrough(new DecompressionStream('gzip') as unknown as TransformStream<Uint8Array, Uint8Array>)
    .pipeThrough(
      new TransformStream<Uint8Array, Uint8Array>({
        transform(chunk, ctrl) {
          total += chunk.length
          if (total > limit) ctrl.error(new Error(`The file is too large to open (over ${Math.round(limit / (1024 * 1024))} MB unpacked)`))
          else ctrl.enqueue(chunk)
        },
      }),
    )
  return new BlobSource(await new Response(unpacked, source.type ? { headers: { 'content-type': source.type } } : undefined).blob(), source.name)
}

/** false for a name that says Office / iWork package: no need to look at its bytes */
export const mayBePlain = (name?: string) => !PACKAGE_EXT.has(extOf(name))

/**
 * No control characters a text file would not have (UTF-16 has a byte order mark). `named`: its name or type says it is
 * text, so some are allowed: the separators in a scanned barcode, the Ctrl+Z an old DOS program ends a file with. A NUL,
 * or many of them, still say it is something else.
 */
function isText(b: Uint8Array, named = false): boolean {
  if ((b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff)) return true
  if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) return false // %PDF
  // (DOS programs fill up the last block of a file with it)
  let end = b.length
  while (named && end && b[end - 1] === 0x1a) end--
  let odd = 0
  for (let i = 0; i < end; i++) {
    const x = b[i]
    if (!(x < 9 || (x > 13 && x < 32 && x !== 27) || x === 0x7f)) continue
    if (!named || !x) return false
    odd++
  }
  // (one in five: a barcode of short fields. Compressed or encrypted bytes have one in ten, but are no UTF-8 either)
  return odd < 3 || odd * (utf8Stats(b).bad > 3 ? 20 : 5) <= end
}

/** the text of a file, in the encoding `readText` reads it in */
export const decodeText = (b: Uint8Array, type?: string, encoding?: string, onWarning?: (text: string) => void): string => readText(b, type, encoding, onWarning).text

/** a web page saved as one file (MHTML: a MIME message whose parts are the HTML and its pictures) */
export const isMhtml = (text: string) => /^\s*(?:(?:From|Subject|Date|MIME-Version|Content-Type):[^\r\n]*\r?\n)+/i.test(text) && /^Content-Type:\s*(?:multipart\/related|text\/html)/im.test(text.slice(0, 2048))

/** The HTML part of an MHTML file (decoded from quoted-printable or base64), or the text when it has none. */
export function mhtmlToHtml(text: string): string {
  const lf = text.replace(/\r\n?/g, '\n')
  const header = (h: string, name: string) => new RegExp(`^${name}:\\s*([^\\n]*(?:\\n[ \\t][^\\n]*)*)`, 'im').exec(h)?.[1].replace(/\n[ \t]+/g, ' ')
  const boundary = /boundary="?([^"\s;]+)"?/i.exec(lf.slice(0, lf.indexOf('\n\n') < 0 ? 2048 : lf.indexOf('\n\n')))?.[1]
  const parts = boundary ? lf.split(`--${boundary}`).slice(1) : [lf]
  for (const part of parts) {
    const cut = part.indexOf('\n\n')
    if (cut < 0) continue
    const head = part.slice(0, cut)
    if (!/^\s*text\/html/i.test(header(head, 'Content-Type') ?? '') && boundary) continue
    let body = part.slice(cut + 2)
    const how = (header(head, 'Content-Transfer-Encoding') ?? '').trim().toLowerCase()
    const charset = /charset="?([^"\s;]+)/i.exec(header(head, 'Content-Type') ?? '')?.[1] ?? 'utf-8'
    let bytes: Uint8Array
    if (how === 'base64') {
      const bin = atob(body.replace(/[^A-Za-z0-9+/=]/g, ''))
      bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0))
    } else if (how === 'quoted-printable') {
      const raw = body.replace(/=\n/g, '').replace(/=([0-9A-F]{2})/gi, (_, h) => String.fromCharCode(parseInt(h, 16)))
      bytes = Uint8Array.from(raw, (c) => c.charCodeAt(0))
    } else bytes = new TextEncoder().encode(body)
    try {
      body = new TextDecoder(charset).decode(bytes)
    } catch {
      body = new TextDecoder().decode(bytes)
    }
    return body
  }
  return text
}

/** extensions that do not tell what a text is, and those of web pages that are not in PLAIN_EXT: the content decides */
const UNTOLD_EXT = new Set(['dat', 'data', 'prn', 'tmp', 'shtml', 'xht', 'mht', 'mhtml'])

/** a name with an extension that says its text is something else than a page or a table (not `Report 12.2026`, `v1.2`) */
const saysOther = (name?: string) => /\.[a-z][\w+-]{0,15}$/i.test(name ?? '') && !UNTOLD_EXT.has(extOf(name))

/**
 * A file with neither a known extension nor a MIME type: SVG, HTML, delimited rows, or text. `other`: its extension says
 * it is no page and no table, so it is code (`x = f(a, b)` on each line is not two columns).
 */
function sniff(text: string, whole: boolean, other = false): PlainFormat {
  // trimStart also drops a byte order mark
  const t = text.trimStart()
  const diagram = sniffDiagram(t)
  if (diagram) return diagram
  if (isSvg(t)) return 'svg'
  if (other) return 'code'
  const lead = t.replace(/^(?:<!--[\s\S]*?-->\s*)+/, '')
  if (
    /^<(!doctype\s+html|html|head|body|table|meta|style|link)[\s>]/i.test(lead) ||
    (lead[0] === '<' && /<\/(p|div|h[1-6]|table|tr|td|th|ul|ol|li|span|a|b|i|em|strong)>/i.test(t))
  ) {
    return 'html'
  }
  const lines = t.split(/\r\n|\r|\n/)
  // the head ends mid-line
  if (!whole) lines.pop()
  const rows = lines.filter((l) => l.trim()).slice(0, 20)
  if (rows.length >= 2) {
    const sep = detectSeparator(rows[0])
    const cols = (l: string) => parseCsv(l, sep)[0]?.length ?? 0
    const n = cols(rows[0])
    if (n >= 2 && rows.every((l) => cols(l) === n)) return sep === '\t' ? 'tsv' : 'csv'
  }
  return 'text'
}

/**
 * The plain format of a file from its name, MIME type and first bytes (`whole`: they are the whole file), or null
 * for an Office / iWork package or a binary file. `language` (a host's hint): a text file is source code in it.
 */
export function plainFormat(name: string | undefined, type: string | undefined, head: Uint8Array, whole: boolean, language?: string): PlainFormat | null {
  // ZIP (a package, whatever its name says); OLE: legacy binary Office or encrypted, the ZIP reader says so
  if (isZip(head) || (head[0] === 0xd0 && head[1] === 0xcf)) return null
  const ext = extOf(name)
  if (PACKAGE_EXT.has(ext)) {
    // .doc / .xls that is HTML, CSV, TSV, MHTML or plain text: read as what it is; XML 2003 and the like say what they are
    if (!SNIFFED_EXT.has(ext) || !head.length || isGzip(head) || !isText(head)) return null
    const text = decodeText(head, type)
    // (RTF under one of these names is converted, not read as text)
    if (/^\s*\{\\(u?rtf|pwd)/.test(text)) return null
    const unread = unreadText(text)
    if (unread) throw new Error(unread)
    return isMhtml(text) ? 'html' : sniff(text, whole)
  }
  // a gzip-compressed plain file (.svgz, .csv.gz): the name inside says the format, also once the server has unpacked it
  const inner = unpackedName(name)
  const byExt = language ? 'code' : PLAIN_EXT[ext] ?? (inner ? PLAIN_EXT[extOf(inner)] : undefined)
  const code = !!(MORE_CODE_EXT[inner ? extOf(inner) : ext] ?? languageOfName(inner ?? name))
  if (isGzip(head)) {
    if (byExt) return byExt
    if (code && inner) return 'code'
    throw new Error(`${name ? `“${name}”` : 'The file'} is a gzip file: only gzip-compressed CSV / text / Markdown / HTML / SVG and diagram files open (.svgz, .csv.gz…)`)
  }
  const mime = MIME[(type ?? '').split(';')[0].trim().toLowerCase()]
  if (!isText(head, !!byExt || code || !!mime)) {
    if (byExt) {
      const what = describeBinary(head)
      throw new Error(`“${name}” is ${what ? `${what}, not a text file` : 'not a text file'}`)
    }
    return null
  }
  if (byExt) return byExt
  if (code && (!mime || mime === 'text') && !isExcelMime(type)) return 'code'
  if (!head.length) return null
  // a diagram or an SVG served as plain text
  if (mime === 'text') {
    const text = new TextDecoder().decode(head)
    return sniffDiagram(text) ?? (isSvg(text) ? 'svg' : saysOther(inner ?? name) ? 'code' : mime)
  }
  if (!mime && isExcelMime(type)) {
    const text = decodeText(head, type)
    const unread = unreadText(text)
    if (unread) throw new Error(unread)
    return isMhtml(text) ? 'html' : sniff(text, whole)
  }
  return mime ?? sniff(new TextDecoder().decode(head), whole, saysOther(inner ?? name))
}

// (no levels, tables or pictures: a file is saved again as what the document shows, see plainmerge)
const fromHtml = (html: string, dom = true): ImportPara[] => importParas(htmlToParas(html, dom))

/** a diagram's pictures, or (when it cannot be drawn) why, and its source */
function diagramParas(lang: DiagramLang, src: string): ImportPara[] {
  try {
    return renderDiagrams(lang, src).map((img) => ({ runs: [], align: 'center', image: { ...img, alt: `${DIAGRAM_NAME[lang]} diagram` } }))
  } catch (e) {
    const why = (e as Error).message || 'unknown error'
    return [
      { runs: [{ text: `${DIAGRAM_NAME[lang]} diagram not drawn: ${why}`, set: { i: true, color: '#9c2a2a' } }] },
      { runs: [{ text: src.trimEnd(), set: { font: 'Courier New', sz: 10 } }] },
    ]
  }
}

/** Append without passing a whole document as function arguments (which can exceed the engine's argument limit). */
function append<T>(target: T[], values: T[]) {
  for (const value of values) target.push(value)
}

/** the runs of a unit of a Markdown file as the document's */
function importRuns(runs: Run[], pictures: SourceUnit['pictures'], head: boolean): ImportRun[] {
  return runs.map((r): ImportRun => {
    const set = {
      ...(r.m & BOLD || head ? { b: true } : {}),
      ...(r.m & ITALIC ? { i: true } : {}),
      ...(r.m & STRIKE ? { strike: true } : {}),
      ...(r.m & CODE ? { font: 'Courier New' } : {}),
    }
    const link = { ...(r.href ? { href: r.href } : {}), ...(r.mk ? { mk: r.mk } : {}) }
    if (r.href) Object.assign(set, { u: 'single', color: '#0563c1' })
    if (r.math) return { text: '', math: r.math, ...link }
    if (r.pic !== undefined) {
      const found = pictures?.find((p) => p.pic === r.pic)
      // (two of one address may have two alt texts: the run has its own)
      const picture = found && dataPicture(found.src, 0, 0, r.alt)
      if (picture) return { text: '', picture, ...link }
      // (not in the document: its words, which the editor shows as a box)
      if (found) {
        const [at, alt] = [cleanAddress(found.src), cleanAlt(r.alt ?? '')]
        const away = { at, ...(alt ? { alt } : {}), ...(r.href ? { linked: true } : {}) }
        const to = r.href ?? webAddress(at)
        return { text: awayWords({ alt, away: at }), away, set: { ...set, ...(to ? { u: 'single', color: '#0563c1' } : {}) }, ...link, ...(to ? { href: to } : {}) }
      }
    }
    return { text: r.t, set, ...link }
  })
}

/** the paragraphs of the document a Markdown file opens as, one for each unit of it */
function markdownDocument({ units }: SourceUnits): ImportPara[] {
  const begun = new Set<object>()
  return units.map((u): ImportPara => {
    if (u.k === 'table') {
      const rows = u.rows.map((r, y) => r.map((runs, x) => ({ paras: [{ runs: importRuns(runs, u.pictures, !y), ...(u.align[x] ? { align: u.align[x] as 'left' } : {}) }] })))
      return { runs: [], table: { borders: true, rows } }
    }
    const place = { ...(u.q ? { quote: u.q } : {}), ...(u.depth && !(u.k === 'text' && u.list) ? { indent: u.depth } : {}) }
    if (u.k === 'rule') return { runs: [], rule: true, ...place }
    if (u.k === 'code') return { runs: u.text ? [{ text: u.text }] : [], code: u.lang, ...place }
    if (u.image) return { runs: [], align: 'center', image: { ...u.image, alt: u.runs[0].alt }, ...place }
    const first = u.listId && !begun.has(u.listId)
    if (u.listId) begun.add(u.listId)
    return {
      runs: importRuns(u.runs, u.pictures, false),
      ...(u.h ? { heading: u.h } : {}),
      ...(u.list ? { list: u.list === 2 ? ('number' as const) : ('bullet' as const), level: u.depth - 1, listId: u.listId } : {}),
      ...(first && u.list === 2 && u.start !== 1 ? { start: u.start } : {}),
      ...place,
    }
  })
}

/** Markdown: the document of the blocks the Markdown reader finds; the source of a diagram (```mermaid, ```plantuml, ```dot) as its drawing */
export function markdownParas(md: string): ImportPara[] {
  return markdownDocument(unitsOfSource(heldText(md).text))
}

/** diagram blocks of web pages: <pre class="mermaid">, <div class="mermaid">, <pre><code class="language-plantuml"> */
const BLOCK_OPEN = /<(pre|div)\b/gi
const CODE_OPEN = /\s*<code\b/iy
const CLASS_VALUE = /\bclass\s*=\s*["'](?=([^"']*)["'])/gi
const DIAGRAM_CLASS = /\b(mermaid|plantuml|graphviz)\b/gi
const LANGUAGE_CLASS = /\blang(?:uage)?-(?=[\w-])/gi

/** the last `word` in the class of a start tag, with what follows it in that value */
function classWord(tag: string, word: RegExp): { match: RegExpMatchArray; rest: string } | null {
  let found: { match: RegExpMatchArray; rest: string } | null = null
  for (const value of tag.matchAll(CLASS_VALUE)) for (const match of value[1].matchAll(word)) found = { match, rest: value[1].slice(match.index! + match[0].length) }
  return found
}

/**
 * The diagram blocks of a web page, in order. Read by hand, each start tag and each end once: as one pattern, the
 * end of the tag and the end of the block were looked for from every `<div` and `<pre`, to the end of a page that has
 * neither (the square of its length).
 */
function* diagramBlocks(html: string): Generator<{ start: number; end: number; lang: string; body: string }> {
  const ends = { div: nextMatch(html, /<\/div>/gi), pre: nextMatch(html, /<\/pre>/gi), code: nextMatch(html, /<\/code>\s*<\/pre>/gi) }
  const open = new RegExp(BLOCK_OPEN)
  // the ">" the last tag looked at of each name ran to: a later one before it holds less of the same tag
  const seen = { div: -1, pre: -1 }
  let gt = -1
  for (let m = open.exec(html); m; m = open.exec(html)) {
    const name = m[1].toLowerCase() as 'div' | 'pre'
    if (gt < open.lastIndex) gt = html.indexOf('>', open.lastIndex)
    if (gt < 0) return
    if (seen[name] === gt) continue
    seen[name] = gt
    let lang = classWord(html.slice(m.index, gt + 1), DIAGRAM_CLASS)?.match[1]
    let from = gt + 1
    let close = lang ? ends[name](from) : null
    if (!close && name === 'pre') {
      CODE_OPEN.lastIndex = gt + 1
      const code = CODE_OPEN.exec(html)
      const codeGt = code ? html.indexOf('>', CODE_OPEN.lastIndex) : -1
      if (codeGt < 0) continue
      const found = classWord(html.slice(gt + 1, codeGt + 1), LANGUAGE_CLASS)
      lang = found ? /^[\w-]+/.exec(found.rest)![0] : undefined
      from = codeGt + 1
      close = lang ? ends.code(from) : null
    }
    if (!close) continue
    const end = close.index + close[0].length
    yield { start: m.index, end, lang: lang!, body: html.slice(from, close.index) }
    open.lastIndex = end
  }
}

/** HTML: the page's text, its diagram blocks as drawings */
export function htmlParas(html: string, dom = true): ImportPara[] {
  const out: ImportPara[] = []
  let at = 0
  for (const block of diagramBlocks(html)) {
    const lang = FENCE_LANG[block.lang.toLowerCase()]
    if (!lang) continue
    append(out, fromHtml(html.slice(at, block.start), dom))
    append(out, diagramParas(lang, decodeEntities(removeEnclosed(block.body.replace(/<br\s*\/?>/gi, '\n'), '<', '>', 1))))
    at = block.end
  }
  append(out, fromHtml(html.slice(at), dom))
  return out
}

/** an SVG file's picture, or (when it has no <svg> element) why, and its text */
function svgParas(src: string): ImportPara[] {
  try {
    return [{ runs: [], align: 'center', image: svgImage(src) }]
  } catch (e) {
    return [
      { runs: [{ text: `SVG picture not drawn: ${(e as Error).message}`, set: { i: true, color: '#9c2a2a' } }] },
      { runs: [{ text: src.trimEnd(), set: { font: 'Courier New', sz: 10 } }] },
    ]
  }
}

/** a document of a file's pictures (an SVG, a diagram's drawings): landscape when they are wide */
function pictureDocx(paras: ImportPara[]): Promise<Blob> {
  const wide = paras.some((p) => p.image && p.image.w > 640 && p.image.w > p.image.h * 1.25)
  return parasToDocx(paras, { landscape: wide })
}

/**
 * Builds the workbook (CSV, TSV) or document (text, Markdown, HTML, SVG, diagrams, code) a plain file opens as; `name`
 * names the sheet, `language` is a source file's.
 */
export function plainToOffice(text: string, format: PlainFormat, name = '', language = '', type = ''): Promise<Blob> {
  switch (format) {
    case 'csv':
    case 'tsv': {
      const sep = format === 'tsv' ? '\t' : detectSeparator(text)
      return rowsToXlsx(parseCsv(text, sep), (unpackedName(name) ?? name).replace(/\.[^./\\]+$/, '') || 'Sheet1', sep === ';')
    }
    case 'text':
      // (the Ctrl+Z an old DOS program ends a file with is no paragraph)
      return parasToDocx(textToParas(text.slice(0, endOfText(text))))
    case 'markdown':
      return parasToDocx(markdownParas(text))
    case 'html':
      if (isExcelHtml(name, type)) {
        const sheets = htmlToSheets(text)
        if (sheets.length === 1 && !sheets[0].name) {
          sheets[0] = { ...sheets[0], name: (unpackedName(name) ?? name).replace(/\.[^./\\]+$/, '') || 'Sheet1' }
        }
        return sheetsToXlsx(sheets)
      }
      return parasToDocx(htmlParas(text))
    case 'svg':
      return pictureDocx(svgParas(text))
    case 'mermaid':
    case 'plantuml':
    case 'graphviz':
      return pictureDocx(diagramParas(format, text))
    case 'code': {
      // one code paragraph (Download as Word); the code view shows the file's own text
      const code = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n')
      return parasToDocx([{ runs: code ? [{ text: code }] : [], code: language }])
    }
  }
}
