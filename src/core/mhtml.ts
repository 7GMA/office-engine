/**
 * A web page saved as one file (MHTML, RFC 2557: a MIME message whose parts are the HTML and what it shows; "Single
 * File Web Page" of Word, often named .doc) as the HTML file it opens as and is saved as. An HTML file has no parts: the
 * pictures the page shows are written into it as data: URLs, or a save would leave them out.
 */
import { decodeEntities, parseHtml, type LElement } from './html'
import { PAGE_LIMITS, tooLarge, ZIP_LIMITS } from './limits'
import { binary, fileName, header, headerText, parseEntity, parseParams, partBytes, splitMultipart, type Entity } from './mail/mime'
import { pictureExt } from './mail/picture'
import { nextMatch } from './scan'
import { isSvg } from './svgfile'
import { readText } from './textfile'

/** parts inside one another, at most */
const MAX_DEPTH = 32

interface Part {
  e: Entity
  type: string
  charset?: string
  /** its Content-Location (else its name) as the file has it, and in full */
  at: string
  url: string
  cid?: string
  /** the picture as a data: URL, null for what is none (made when it is asked for) */
  data?: string | null
}

const unbracketed = (id: string | undefined) => id?.trim().replace(/^<|>$/g, '')

/** the base of a page that does not say where it was: compared with, never loaded */
const NOWHERE = 'http://page.invalid/'

/** An address in full, as it is compared: no fragment, `\` as `/`, percent-encoding undone. */
function fullAddress(ref: string, base: string): string {
  let url = ref.trim().replace(/\\/g, '/')
  if (/^[a-z]:\//i.test(url)) url = 'file:///' + url
  for (const b of [base, NOWHERE]) {
    try {
      const u = new URL(url, b)
      u.hash = ''
      url = u.href
      break
    } catch {
      // (not an address, or relative to one that has no folders, as cid: is)
    }
  }
  try {
    return decodeURIComponent(url)
  } catch {
    return url
  }
}

/** an address without what programs write differently on the two sides: its case, the spaces of a folded header */
const loosely = (url: string) => url.normalize('NFC').toLowerCase().replace(/\s+/g, '')

/** a relative address (or one of a file on a disk) without the way up or down to it */
const pathOf = (at: string) => loosely(fullAddress(at, NOWHERE)).replace(/^[a-z]+:\/\/[^/]*/, '')

/** the parts of a message that are no multipart, those of nested ones in their place */
function leaves(e: Entity, base: string, out: Part[] = [], depth = 0): Part[] {
  const { value: type, params } = parseParams(header(e, 'content-type'))
  const at = headerText(e, 'content-location').trim()
  if (type.startsWith('multipart/') && params.boundary) {
    if (depth < MAX_DEPTH) for (const p of splitMultipart(e.body, params.boundary)) leaves(parseEntity(p), at ? fullAddress(at, base) : base, out, depth + 1)
    return out
  }
  const cid = unbracketed(header(e, 'content-id'))
  const named = at || (params.name ?? parseParams(header(e, 'content-disposition')).params.filename ?? '')
  out.push({ e, type, charset: params.charset, at: named, url: named && fullAddress(named, base), ...(cid ? { cid } : {}) })
  return out
}

/** the part an address of the page names, or undefined */
function finder(parts: Part[], base: string): (ref: string) => Part | undefined {
  const exact = new Map<string, Part>()
  const loose = new Map<string, Part>()
  const byName = new Map<string, { part: Part; path: string }[]>()
  const last = (path: string) => path.slice(path.lastIndexOf('/') + 1)
  for (const p of parts) {
    for (const url of [p.url, p.cid && fullAddress('cid:' + p.cid, NOWHERE)]) {
      if (!url) continue
      if (!exact.has(url)) exact.set(url, p)
      if (!loose.has(loosely(url))) loose.set(loosely(url), p)
    }
    const path = p.at && pathOf(p.at)
    const same = byName.get(last(path))
    if (same) same.push({ part: p, path })
    else if (last(path)) byName.set(last(path), [{ part: p, path }])
  }
  return (ref) => {
    const url = fullAddress(ref, base)
    const found = exact.get(url) ?? loose.get(loosely(url))
    if (found || /^\s*(?:\/\/|(?!file:)[a-z][a-z\d+.-]+:)/i.test(ref)) return found
    // (the page, or the picture, does not say its folder, or says another one: the one whose path ends like this one)
    const path = pathOf(ref)
    const near = byName.get(last(path))?.filter((p) => p.path.endsWith(path) || path.endsWith(p.path))
    return near?.length === 1 ? near[0].part : undefined
  }
}

/** pictures whose bytes are not looked at. (One that says it is a PNG, JPEG, GIF, BMP or WebP and is not is no picture.) */
const OTHER = /^image\/(?:avif|apng|hei[cf]|jxl|jp2|tiff?|x-tiff|(?:x-|vnd\.microsoft\.)icon|(?:x-)?[ew]m[fz])$/

/**
 * A part as the data: URL of a picture, null when it is none. The type is the one its bytes say, or one that can only be
 * a picture's: it goes where a browser shows a picture and runs nothing in it, not where the page would load a document.
 */
function pictureData(p: Part): string | null {
  if (p.data !== undefined) return p.data
  const bytes = partBytes(p.e)
  const ext = pictureExt(bytes)
  const type = ext
    ? `image/${ext}`
    : p.type === 'image/svg+xml'
      ? isSvg(new TextDecoder().decode(bytes)) && p.type
      : OTHER.test(p.type) && bytes.length > 0 && p.type
  return (p.data = type ? `data:${type};base64,${btoa(binary(bytes))}` : null)
}

/** an address in the page: where it stands (its quotes left out) */
interface Ref {
  from: number
  to: number
  url: string
  /** it stands without quotes */
  bare?: boolean
}

const ATTR = /([^\s"'<>/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g
/** the attributes of an element that name a picture, and can name nothing that runs (not an `<iframe>`, an `<object>`, a link) */
const PICTURE_ATTRS: Record<string, string[]> = { IMG: ['src'], IMAGE: ['src', 'href', 'xlink:href'], INPUT: ['src'], VIDEO: ['poster'], 'V:IMAGEDATA': ['src'], 'V:FILL': ['src'] }
/** a quote, also as it stands in an attribute */
const QUOTE = `(?:["']|&(?:quot|apos|#0*3[49]|#x0*2[27]);)`
const OPENS = new RegExp(`^${QUOTE}`, 'i')
const CLOSES = new RegExp(`${QUOTE}$`, 'i')
/** an address longer than this is none of a part (a data: URL) */
const MAX_ADDRESS = 4096

/** the `url(…)` of a style, which stands at `at` in the page */
function cssRefs(css: string, at: number, decode: (s: string) => string, out: Ref[]): void {
  const open = /url\(/gi
  while (open.exec(css)) {
    const from = open.lastIndex
    const end = css.indexOf(')', from)
    if (end < 0) return
    open.lastIndex = end
    if (end - from > MAX_ADDRESS) continue
    const inner = css.slice(from, end).trimEnd()
    const url = inner.trimStart().replace(OPENS, '')
    const start = at + from + inner.length - url.length
    const bare = url.replace(CLOSES, '')
    if (bare) out.push({ from: start, to: start + bare.length, url: decode(bare) })
  }
}

/** the addresses of pictures in the elements of the page, in order; not those in comments, scripts and the like */
function pictureRefs(html: string, root: LElement): { refs: Ref[]; base?: string } {
  const refs: Ref[] = []
  let base: { from: number; url: string } | undefined
  const todo: LElement[] = [root]
  while (todo.length) {
    for (const k of todo.pop()!.childNodes) {
      if (k.nodeType !== 1) continue
      const el = k as LElement
      todo.push(el)
      if (el.css) cssRefs(el.css, el.inner, (s) => s, refs)
      const names = PICTURE_ATTRS[el.tagName] ?? []
      if (el.tagName === 'BASE' && el.getAttribute('href') && !(base && base.from < el.from)) base = { from: el.from, url: el.getAttribute('href')! }
      const wanted = [...names, 'background', 'style'].filter((a) => el.getAttribute(a))
      if (!wanted.length) continue
      const start = el.from + 1 + el.tagName.length
      for (const m of html.slice(start, el.inner).matchAll(ATTR)) {
        const name = m[1].toLowerCase()
        // (of one given twice the first counts)
        if (!wanted.includes(name)) continue
        wanted.splice(wanted.indexOf(name), 1)
        const value = m[2] ?? m[3] ?? m[4] ?? ''
        const to = start + m.index + m[0].length - (m[4] === undefined ? 1 : 0)
        if (name === 'style') cssRefs(value, to - value.length, decodeEntities, refs)
        else if (value.length <= MAX_ADDRESS) refs.push({ from: to - value.length, to, url: decodeEntities(value), ...(m[4] !== undefined ? { bare: true } : {}) })
      }
    }
  }
  return { refs: refs.sort((a, b) => a.from - b.from), base: base?.url }
}

/**
 * Word writes a picture twice: as VML in a comment for itself, `<!--[if gte vml 1]>…<![endif]-->`, and as the `<img>`
 * that all others show, `<![if !vml]>…<![endif]>`, often of another part. The parts of the first kind whose `<img>` is
 * in the page (`written`: where pictures were written, in order).
 */
function shownOtherwise(html: string, written: number[], find: (ref: string) => Part | undefined): Set<Part> {
  const out = new Set<Part>()
  const endif = nextMatch(html, /<!\[endif\]/gi)
  let k = 0
  for (let at = html.indexOf('<!--'); at >= 0; ) {
    const end = html.indexOf('-->', at + 4)
    if (end < 0) break
    if (/^\[if [^\]]*\bvml\b/i.test(html.slice(at + 4, at + 64)) && /^\s*<!\[if !vml\]/i.test(html.slice(end + 3, end + 64))) {
      const close = endif(end)?.index ?? html.length
      while (k < written.length && written[k] < end) k++
      if (k < written.length && written[k] < close) {
        for (const [tag] of html.slice(at + 4, end).matchAll(/<v:(?:imagedata|fill)\b[^<>]*/gi)) {
          const src = /\ssrc\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag)
          const p = src && find(decodeEntities(src[1] ?? src[2]))
          if (p) out.add(p)
        }
      }
    }
    at = html.indexOf('<!--', end + 3)
  }
  return out
}

const PICTURE_NAME = /\.(?:png|jpe?g|gif|bmp|webp|svg|tiff?|[ew]m[fz])$/i

/** what a picture is called in a message: the last of its address */
const nameOf = (p: Part) => fileName(p.at ? fullAddress(p.at, NOWHERE).replace(/^.*\//s, '') : p.cid ?? '').slice(0, 80) || p.type

/** the names for a message: the first ten, and that there are more */
const listed = (parts: Iterable<Part>) => {
  const names = [...new Set(Array.from(parts, nameOf))]
  return names.length > 10 ? `${names.slice(0, 10).join(', ')}…` : names.join(', ')
}

/**
 * The page of an MHTML file, its pictures in it (unless `pictures` is false: a workbook takes none); the file's text
 * when it has no page. `encoding`: of a part that does not say its own. `warn` is told which pictures could not be put in.
 */
export function mhtmlToHtml(bytes: Uint8Array, opts: { pictures?: boolean; encoding?: string; warn?: (text: string) => void } = {}): string {
  if (bytes.length > ZIP_LIMITS.string) throw tooLarge('The file', ZIP_LIMITS.string, 'of text')
  // (an export may begin with an empty line)
  const top = parseEntity(binary(bytes).replace(/^\s+/, ''))
  const { value, params } = parseParams(header(top, 'content-type'))
  const parts = leaves(top, NOWHERE)
  const isPage = (p: Part) => /^(?:text\/html|application\/xhtml\+xml)$/.test(p.type)
  const start = unbracketed(params.start)
  // (a multipart that does not say what is between its parts: all of it is the page)
  const page = parts.find((p) => start && p.cid === start && isPage(p)) ?? parts.find(isPage) ?? (value.startsWith('multipart/') && !params.boundary ? parts[0] : undefined)
  // (one that says UTF-8 and is not is read as what it is)
  const charset = page?.charset && !/^utf-?8$/i.test(page.charset) ? page.charset : page?.charset ? undefined : opts.encoding
  const html = readText(page ? partBytes(page.e) : bytes, charset && `text/html; charset=${charset}`, undefined, opts.warn, true).text
  if (!page || opts.pictures === false || parts.length < 2) return html

  const { refs, base } = pictureRefs(html, parseHtml(html, true))
  const others = parts.filter((p) => p !== page)
  const find = finder(others, base ? fullAddress(base, page.url || NOWHERE) : page.url || NOWHERE)
  const out: string[] = []
  const inPage = new Set<Part>()
  const onlyOnce = new Set<Part>()
  const written: number[] = []
  let at = 0
  let length = html.length
  let again = 0
  for (const r of refs) {
    const p = /^\s*data:/i.test(r.url) ? undefined : find(r.url)
    const data = p && pictureData(p)
    if (!p || !data) continue
    const size = data.length + 2
    if (length + size > ZIP_LIMITS.string || (inPage.has(p) && again + size > PAGE_LIMITS.again)) {
      if (inPage.has(p)) onlyOnce.add(p)
      continue
    }
    if (inPage.has(p)) again += size
    inPage.add(p)
    written.push(r.from)
    length += size
    out.push(html.slice(at, r.from), r.bare ? `"${data}"` : data)
    at = r.to
  }
  out.push(html.slice(at))

  const elsewhere = shownOtherwise(html, written, find)
  const lost = others.filter((p) => (p.type.startsWith('image/') || PICTURE_NAME.test(p.at)) && !inPage.has(p) && !elsewhere.has(p))
  if (lost.length) opts.warn?.(`Pictures of this web page that are not shown, and that a save leaves out: ${listed(lost)}`)
  if (onlyOnce.size) opts.warn?.(`Pictures of this web page that are used too often to be shown everywhere, or to be saved everywhere: ${listed(onlyOnce)}`)
  return out.join('')
}
