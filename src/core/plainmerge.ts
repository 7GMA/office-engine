/**
 * A Markdown / HTML file saved after it was edited as a document. The document model holds only what the importer
 * understands (paragraphs of formatted runs: no nested lists, tables, code blocks, quotes, front matter, pictures
 * inside text), so writing the file from the model alone drops the rest. Instead the source is cut into chunks, each
 * knowing the paragraphs it imported as; the edited document is aligned with the imported paragraphs, a chunk whose
 * paragraphs all came back unchanged is kept verbatim, and only what was edited is written from the model.
 */
import type { Block, Inline, Paragraph, TexMath } from './docx/types'
import { headingLook, type ImportPara } from './convert'
import { closesFence, fenceOf, htmlParas, markdownParas } from './plain'

/** the text of a code block as it reads (tracked deletions and hidden text left out) */
export const codeText = (runs: Inline[]) => runs.map((r) => (r.t === 'text' && !r.s.vanish && r.tc?.k !== 'del' ? r.text : '')).join('')

export type MergeFormat = 'markdown' | 'html'

const MONO = /courier|mono|consolas|menlo|fira code|source code/i
const ORDERED = /^[\da-zA-Z]{1,4}[.)]$/

interface Part {
  key: string
  text: string
}

/** runs of equal look as one, whitespace taking the look of what is before it; '' when there is no text */
function runsKey(parts: { key: string; text: string }[], lookless: boolean): string {
  const out: Part[] = []
  for (const p of parts) {
    if (!p.text) continue
    const last = out[out.length - 1]
    if (last && (last.key === p.key || !p.text.trim())) last.text += p.text
    else if (last && !last.text.trim()) {
      last.key = p.key
      last.text += p.text
    } else out.push({ key: p.key, text: p.text })
  }
  // (white space alone is no text, whatever its look: a link around a picture that is not shown)
  if (!out.some((p) => p.text.trim())) return ''
  // white space between two runs belongs to the first, and none counts at the ends of the paragraph: a browser shows
  // "<a>guide </a> text" and "<a>guide</a> text" alike, and the document holds either
  for (let i = 1; i < out.length; i++) {
    const lead = /^\s+/.exec(out[i].text)
    if (!lead) continue
    out[i - 1].text += lead[0]
    out[i].text = out[i].text.slice(lead[0].length)
  }
  out[0].text = out[0].text.trimStart()
  out[out.length - 1].text = out[out.length - 1].text.trimEnd()
  return out.map((p) => `${lookless ? '' : p.key}\u0001${p.text.replace(/\s+/g, ' ')}`).join('\u0002')
}

/** what a paragraph's signature reads, whatever it looks like */
const sigText = (sig: string): string => {
  if (sig === 'IMG' || sig.startsWith('CODE|')) return sig
  const runs = sig.slice(sig.indexOf('|', sig.indexOf('|') + 1) + 1)
  return runs.split('\u0002').map((x) => x.slice(x.indexOf('\u0001') + 1)).join('').replace(/\s+/g, ' ').trim()
}

const norm = (c: string | undefined) => (c ?? '').replace('#', '').toLowerCase()

/** a formula: its TeX as written, whatever its look */
const mathPart = (m: TexMath) => ({ key: 'm', text: m.delim + m.tex + m.delim })
/** a code block: its language and its exact text (an edit of its spaces is an edit), as the document holds it */
const codeSig = (lang: string, text: string) => `CODE|${lang}|${text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\uFFFE\uFFFF]/g, '')}`

/** what the paragraph reads and looks like, for telling an edited one from one that came back as imported */
function importSig(p: ImportPara, format: MergeFormat): string {
  if (p.image) return 'IMG'
  if (p.code !== undefined) return codeSig(p.code, p.runs.map((r) => r.text).join(''))
  const link = (r: { href?: string }) => (r.href ? 'a' + r.href : '')
  // in a Markdown heading, what its style gives all of it says nothing of a run: the bold or italic of its level, and
  // its color. An underline or a highlight is left out too: neither can be written there, and the line, written again,
  // would only lose the marks it has. (The looks of a heading of an HTML file are not told apart.)
  const level = format === 'markdown' ? (p.heading ?? 0) : 0
  const given = headingLook(level)
  const parts = p.runs.map((r) => {
    if (r.math) return mathPart(r.math)
    const s = r.set ?? {}
    const href = link(r)
    const key = [s.b && !given.b ? 'b' : '', s.i && !given.i ? 'i' : '', s.strike ? 's' : '', !href && !level && s.u && s.u !== 'none' ? 'u' : '', s.font && MONO.test(s.font) ? 'c' : '', href, !href && !level && s.color ? 'k' + norm(s.color) : '', !level && s.hl ? 'h' + norm(s.hl) : ''].join('')
    return { key, text: r.text }
  })
  const text = runsKey(parts, !!p.heading && format === 'html')
  return text ? `${p.heading ?? 0}|${p.list ?? ''}|${text}` : ''
}

function blockSig(b: Block, format: MergeFormat): string {
  if (b.t !== 'p') return 'TABLE' + Math.random()
  const p: Paragraph = b
  if (p.code !== undefined) return codeSig(p.code, codeText(p.runs))
  const lvl = p.ps.outline
  const heading = lvl !== undefined && lvl < 6
  const list = p.marker ? (ORDERED.test(p.marker.text.trim()) ? 'number' : 'bullet') : ''
  const parts: { key: string; text: string }[] = []
  const level = format === 'markdown' && heading ? lvl + 1 : 0
  const given = headingLook(level)
  let img = false
  for (const r of p.runs as Inline[]) {
    if (r.t === 'img') {
      if (r.tc?.k !== 'del') img = true
      continue
    }
    if ((r.t !== 'text' && r.t !== 'ref') || r.tc?.k === 'del' || r.s.vanish) continue
    if (r.t === 'ref' && r.math) {
      parts.push(mathPart(r.math))
      continue
    }
    const href = r.t === 'text' && r.href ? 'a' + r.href : ''
    const s = r.s
    const key = [s.b && !given.b ? 'b' : '', s.i && !given.i ? 'i' : '', s.strike || s.dstrike ? 's' : '', !href && !level && s.u && s.u !== 'none' ? 'u' : '', s.font && MONO.test(s.font) ? 'c' : '', href, !href && !level && s.color && s.color !== 'auto' ? 'k' + norm(s.color) : '', !level && s.hl && s.hl !== 'none' ? 'h' + norm(s.hl) : ''].join('')
    parts.push({ key, text: r.text })
  }
  if (img && !parts.length) return 'IMG'
  const text = runsKey(parts, heading && format === 'html')
  return text ? `${heading ? lvl + 1 : 0}|${list}|${text}` : ''
}

// ---------------------------------------------------------------- chunks

const lines = (s: string) => (s.match(/[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+$/g) ?? []) as string[]
const LI = /^\s*(?:[-*+]|\d+[.)])\s/

/** Markdown cut at its block boundaries (every character belongs to a chunk); `fine`: also at headings, rules and code blocks */
function markdownChunks(src: string, fine: boolean): string[] {
  const ls = lines(src)
  const chunks: string[] = []
  let cur = ''
  let curStart = ''
  const push = () => {
    if (cur) chunks.push(cur)
    cur = ''
    curStart = ''
  }
  let blankBefore = false
  for (let k = 0; k < ls.length; k++) {
    const line = ls[k]
    const blank = !line.trim()
    if (!blank && blankBefore) {
      // after blank lines: a new chunk, unless the block goes on (the same list, a quote)
      const cont = (LI.test(curStart) && (LI.test(line) || /^(?: {2,}|\t)/.test(line))) || (/^\s*>/.test(curStart) && /^\s*>/.test(line))
      if (!cont) push()
    }
    blankBefore = blank && !!cur
    const fence = fenceOf(line)
    if (fence) {
      // a code block is one unit, blank lines in it or not (it ends as markdownParas ends it)
      if (fine) push()
      let j = k + 1
      while (j < ls.length && !closesFence(ls[j], fence)) j++
      if (!cur) curStart = line
      cur += ls.slice(k, j + 1).join('')
      k = j
      if (fine) {
        // blank lines after the block belong to it
        while (k + 1 < ls.length && !ls[k + 1].trim()) cur += ls[++k]
        push()
      }
      continue
    }
    const heading = /^\s{0,3}#{1,6}\s/.test(line) || /^\s{0,3}([-*_])(\s*\1){2,}\s*$/.test(line)
    if (fine && heading) push()
    if (!cur) curStart = line
    cur += line
    if (fine && heading) {
      while (k + 1 < ls.length && !ls[k + 1].trim()) cur += ls[++k]
      push()
    }
  }
  push()
  return chunks
}

/** front matter stays with the first chunk: it is one block however many blank lines it has */
function withFrontMatter(chunks: string[]): string[] {
  if (!/^﻿?---[ \t]*(\r\n|\r|\n|$)/.test(chunks[0] ?? '')) return chunks
  let acc = ''
  for (let at = 0; at < chunks.length; at++) {
    acc += chunks[at]
    if (/(^|[\r\n])(---|\.\.\.)[ \t]*(\r\n|\r|\n|$)/.test(acc.replace(/^﻿?---[ \t]*(\r\n|\r|\n)/, ''))) return [acc, ...chunks.slice(at + 1)]
  }
  return chunks
}

const BLOCKS = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'TR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'UL', 'OL', 'TABLE', 'TBODY', 'THEAD', 'DL', 'DT', 'DD', 'FIGURE', 'HR', 'HEAD', 'SCRIPT', 'STYLE', 'MAIN', 'NAV', 'ASIDE', 'FORM', 'FIELDSET', 'DETAILS', 'ADDRESS', 'CENTER', 'NOSCRIPT', 'TEMPLATE', 'BODY', 'HTML'])
const CONTAINERS = new Set(['DIV', 'SECTION', 'ARTICLE', 'MAIN', 'HEADER', 'FOOTER', 'NAV', 'ASIDE', 'CENTER', 'BODY', 'HTML'])
const VOID = new Set(['AREA', 'BASE', 'BR', 'COL', 'EMBED', 'HR', 'IMG', 'INPUT', 'LINK', 'META', 'PARAM', 'SOURCE', 'TRACK', 'WBR'])
const RAW = new Set(['SCRIPT', 'STYLE', 'TEXTAREA', 'TITLE', 'XMP', 'IFRAME', 'NOEMBED', 'NOFRAMES', 'NOSCRIPT'])
const ENDS_P = new Set(['ADDRESS', 'ARTICLE', 'ASIDE', 'BLOCKQUOTE', 'DIV', 'DL', 'FIGURE', 'FOOTER', 'FORM', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'HEADER', 'HR', 'MAIN', 'NAV', 'OL', 'P', 'PRE', 'SECTION', 'TABLE', 'UL'])

/** an HTML file cut at its top-level blocks (every character belongs to a chunk); `descend`: containers (div, section…) are cut inside */
function htmlChunks(src: string, descend: boolean): string[] {
  const n = src.length
  const cuts = new Set<number>()
  const stack: string[] = []
  const wrap: string[] = []
  // an inline run (text, <b>, <a>, <br>…) at the top level, its first character's position
  let run = -1
  let i = 0
  const closeRun = (at: number) => {
    if (run >= 0) cuts.add(at)
    run = -1
  }
  while (i < n) {
    const lt = src.indexOf('<', i)
    const textEnd = lt < 0 ? n : lt
    if (textEnd > i && !stack.length && run < 0 && /\S/.test(src.slice(i, textEnd))) {
      cuts.add(i + (src.slice(i, textEnd).length - src.slice(i, textEnd).trimStart().length))
      run = i
    }
    if (lt < 0) break
    i = lt
    if (src.startsWith('<!--', i)) {
      const e = src.indexOf('-->', i + 4)
      i = e < 0 ? n : e + 3
      continue
    }
    const next = src[i + 1]
    if (next === '!' || next === '?') {
      const e = src.indexOf('>', i)
      i = e < 0 ? n : e + 1
      continue
    }
    const end = next === '/'
    const m = /^[A-Za-z][^\s/>]*/.exec(src.slice(i + (end ? 2 : 1), i + 66))
    if (!m) {
      i++
      continue
    }
    let j = i + (end ? 2 : 1) + m[0].length
    for (let q = ''; j < n; j++) {
      const ch = src[j]
      if (q) {
        if (ch === q) q = ''
      } else if (ch === '"' || ch === "'") q = ch
      else if (ch === '>') break
    }
    const tagEnd = Math.min(j + 1, n)
    const tag = m[0].toUpperCase()
    if (end) {
      const k = stack.lastIndexOf(tag)
      if (k >= 0) {
        stack.length = k
        // (an inline element that ends inside a run of text does not end the run: "<a>Home</a> | <a>About</a>" is one paragraph)
        if (!stack.length && run < 0) cuts.add(tagEnd)
      } else if (!stack.length && descend && wrap[wrap.length - 1] === tag) {
        wrap.pop()
        closeRun(i)
        cuts.add(i)
        cuts.add(tagEnd)
      } else if (!stack.length && BLOCKS.has(tag)) {
        closeRun(i)
        cuts.add(i)
        cuts.add(tagEnd)
      }
      i = tagEnd
      continue
    }
    if (stack.length && stack[stack.length - 1] === 'P' && ENDS_P.has(tag)) {
      stack.pop()
      if (!stack.length) cuts.add(i)
    }
    if (!stack.length) {
      if (BLOCKS.has(tag)) {
        closeRun(i)
        cuts.add(i)
        if (descend && CONTAINERS.has(tag)) {
          wrap.push(tag)
          cuts.add(tagEnd)
          i = tagEnd
          continue
        }
      } else if (run < 0) {
        cuts.add(i)
        run = i
      }
    }
    if (RAW.has(tag)) {
      const close = new RegExp(`</${tag}[\\s/>]`, 'ig')
      close.lastIndex = tagEnd
      const e = close.exec(src)
      i = e ? src.indexOf('>', e.index) + 1 || n : n
      if (!stack.length && BLOCKS.has(tag)) cuts.add(i)
      continue
    }
    if (!VOID.has(tag)) stack.push(tag)
    else if (!stack.length && BLOCKS.has(tag)) cuts.add(tagEnd)
    i = tagEnd
  }
  const at = [...cuts].filter((c) => c > 0 && c < n).sort((a, b) => a - b)
  const out: string[] = []
  let from = 0
  for (const c of at) {
    if (c > from) out.push(src.slice(from, c))
    from = c
  }
  if (from < n) out.push(src.slice(from))
  return out
}

// ---------------------------------------------------------------- list lines

/** a line that is an item with text: its indent, marker, the spaces after it, its task box */
const ITEM = /^([ \t]*)([-*+]|\d{1,9}[.)])([ \t]+)(\[[ xX]\][ \t]+)?(?=\S)/
const RULE = /^\s{0,3}([-*_])(\s*\1){2,}\s*$/

/** a paragraph's kind: a heading of a level, a list item of a kind, a picture, code of a language */
const shape = (sig: string) => sig.split('|', 2).join('|')

/** whether the paragraph was indented in the editor (an import of Markdown is flat) */
const indented = (p: Paragraph) => Math.round(((p.ps.indL ?? 36) - 36) / 36) > 0

/**
 * A list of which only the text of items was edited, with each edited item written again behind the marker it has and
 * every other line as it was. `now`: the document's paragraphs, one for each the chunk has, and whether each is to be
 * written. null when that is not certain: a line of the chunk is not blank, an item or more of the item above it, a
 * paragraph is no longer of its kind, an edited item does not take one line, or the result does not read as the document.
 */
function relisted(chunk: Chunk, now: { b: Block; sig: string; edited: boolean }[], write: (blocks: Block[]) => string): string | null {
  const ls = lines(chunk.text)
  /** the lines of each item: from, to */
  const items: [number, number][] = []
  for (let k = 0; k < ls.length; k++) {
    const l = ls[k]
    if (!l.trim()) continue
    const last = items[items.length - 1]
    if (!RULE.test(l) && ITEM.test(l)) items.push([k, k + 1])
    // (indented, right under the item, and not the beginning of a block of its own, a quote's included)
    else if (last?.[1] === k && /^\s{2,}/.test(l) && !BLOCK_START.test(l.trimStart()) && !l.trimStart().startsWith('>')) last[1] = k + 1
    else return null
  }
  if (items.length !== now.length) return null
  for (const [x, { b, sig, edited }] of now.entries()) {
    if (b.t !== 'p' || !b.marker || indented(b) || shape(sig) !== shape(chunk.sigs[x])) return null
    if (!edited) continue
    const [from, to] = items[x]
    const had = ITEM.exec(ls[from])!
    const md = write([b]).replace(/\s+$/, '')
    const marker = /^[ \t]*(?:-|\d+[.)])[ \t]+/.exec(md)
    if (!marker || /[\r\n]/.test(md)) return null
    let body = md.slice(marker[0].length)
    let task = ''
    // a task stays one: the reader shows its box as a character
    if (had[4] && /^[☐☑]/.test(body)) {
      task = body[0] === '☐' ? '[ ] ' : had[4].includes('X') ? '[X] ' : '[x] '
      body = body.slice(1).trimStart()
    }
    ls[from] = had[1] + had[2] + had[3] + task + body + (/(\r\n|\r|\n)$/.exec(ls[to - 1])?.[0] ?? '')
    ls.fill('', from + 1, to)
  }
  const text = ls.join('')
  const read = markdownParas(text, false)
    .map((p) => importSig(p, 'markdown'))
    .filter(Boolean)
  const same = (a: string, b: string) => shape(a) === shape(b) && sigText(a) === sigText(b)
  return read.length === now.length && read.every((s, x) => same(s, now[x].sig)) ? text : null
}

// ---------------------------------------------------------------- merge

interface Chunk {
  text: string
  /** the paragraphs it imports as (signatures) */
  sigs: string[]
}

function chunked(src: string, format: MergeFormat): Chunk[] | null {
  const parse = (t: string) => (format === 'markdown' ? markdownParas(t, false) : htmlParas(t, false))
  const sigsOf = (t: string) => parse(t).map((p) => importSig(p, format)).filter(Boolean)
  const whole = sigsOf(src)
  const attempts = format === 'markdown' ? [withFrontMatter(markdownChunks(src, true)), withFrontMatter(markdownChunks(src, false))] : [htmlChunks(src, true), htmlChunks(src, false)]
  for (const texts of attempts) {
    if (texts.join('') !== src) continue
    const chunks = texts.map((text) => ({ text, sigs: sigsOf(text) }))
    // the chunks hold the file's paragraphs, in order, each reading the same. Not looking the same: a chunk read alone
    // is outside its containers, and has not the color or the font a <div style> gives its text
    const alone = chunks.flatMap((c) => c.sigs)
    if (alone.length !== whole.length || alone.some((x, i) => sigText(x) !== sigText(whole[i]))) continue
    // so each chunk's paragraphs are taken as the whole file has them, which is how the document has them
    let at = 0
    for (const c of chunks) {
      c.sigs = whole.slice(at, at + c.sigs.length)
      at += c.sigs.length
    }
    return chunks
  }
  return null
}

/** the longest common subsequence of two lists, as for each of `b` the index in `a` it pairs with (-1: none); null when too big */
function align(a: string[], b: string[]): Int32Array | null {
  const m = new Int32Array(b.length).fill(-1)
  let lo = 0
  while (lo < a.length && lo < b.length && a[lo] === b[lo]) m[lo] = lo, lo++
  let ea = a.length
  let eb = b.length
  while (ea > lo && eb > lo && a[ea - 1] === b[eb - 1]) ea--, eb--, m[eb] = ea
  const n = ea - lo
  const k = eb - lo
  if (n * k > 4e6) return null
  // lengths of the common subsequence of the tails, a[lo + x..] and b[lo + y..]
  const w = k + 1
  const t = new Int32Array((n + 1) * w)
  for (let x = n - 1; x >= 0; x--)
    for (let y = k - 1; y >= 0; y--) t[x * w + y] = a[lo + x] === b[lo + y] ? t[(x + 1) * w + y + 1] + 1 : Math.max(t[(x + 1) * w + y], t[x * w + y + 1])
  for (let x = 0, y = 0; x < n && y < k; ) {
    if (a[lo + x] === b[lo + y]) m[lo + y++] = lo + x++
    else if (t[(x + 1) * w + y] >= t[x * w + y + 1]) x++
    else y++
  }
  return m
}

/**
 * A block quote chunk as its rows: each line with text is one paragraph (the importer makes one per `>` line), the `>`
 * lines without text before it are its `pre`, the lines after the last one its `tail`. null when the chunk is not just
 * such lines (a lazy continuation, a multi-line formula), then it is rewritten whole.
 */
/** a line that begins a block of its own: it does not go on with the quote above it */
const BLOCK_START = /^\s{0,3}(#{1,6}(\s|$)|[-*+]\s|\d+[.)]\s|```|~~~|\||<|([-*_])(\s*\3){2,}\s*$|=+\s*$)/

function quoteRows(c: Chunk): { rows: { pre: string; line: string }[]; tail: string } | null {
  if (!/^\s*>/.test(c.text)) return null
  const rows: { pre: string; line: string }[] = []
  // a row with the row before it: lines of one paragraph (the second way of reading the quote, below)
  const joined: boolean[] = []
  let pre = ''
  for (const l of lines(c.text)) {
    const marked = /^\s*>/.test(l)
    if (marked && /\S/.test(l.replace(/^\s*>/, ''))) {
      joined.push(rows.length > 0 && !pre)
      rows.push({ pre, line: l })
      pre = ''
    } else if (marked || !l.trim()) pre += l
    // a line without its `>` right under a line of the quote goes on with it (a "lazy" line)
    else if (rows.length && !pre && !BLOCK_START.test(l)) {
      joined.push(true)
      rows.push({ pre: '', line: l })
    } else return null
  }
  if (rows.length === c.sigs.length) return { rows, tail: pre }
  // the lines read as one paragraph each did not give the quote's paragraphs: lines that follow each other as one
  const paras: { pre: string; line: string }[] = []
  rows.forEach((r, i) => {
    if (joined[i]) paras[paras.length - 1].line += r.line
    else paras.push({ ...r })
  })
  return paras.length === c.sigs.length ? { rows: paras, tail: pre } : null
}

/** a paragraph of the edited document as lines of a block quote: no italic (the importer gives a quote its own), `> ` before each line */
function quoted(b: Block, write: (blocks: Block[]) => string, eol: string): string {
  const plain = b.t === 'p' ? { ...b, runs: b.runs.map((r) => (r.t === 'text' ? { ...r, s: { ...r.s, i: undefined } } : r)) } : b
  return write([plain as Block]).replace(/\s+$/, '').split(/\r?\n/).map((l) => (l ? `> ${l}` : '>')).join(eol) + eol
}

/**
 * The file's text after the document was edited: what came back unchanged as it was in `source`, the rest written by
 * `write` from the edited blocks. null when the source cannot be told apart that way (the caller then writes the
 * whole file from the model).
 */
export function mergeSource(source: string, format: MergeFormat, blocks: Block[], write: (blocks: Block[]) => string): string | null {
  const chunks = chunked(source, format)
  if (!chunks) return null
  const a: string[] = []
  const owner: number[] = []
  chunks.forEach((c, k) =>
    c.sigs.forEach((s) => {
      a.push(s)
      owner.push(k)
    }),
  )
  const units = blocks.map((b) => ({ b, sig: blockSig(b, format) })).filter((u) => u.sig)
  const m = align(a, units.map((u) => u.sig))
  if (!m) return null
  const matched = new Uint8Array(a.length)
  const at = new Int32Array(a.length).fill(-1)
  m.forEach((i, j) => {
    if (i >= 0) {
      matched[i] = 1
      at[i] = j
    }
  })
  // chunks with no paragraph (front matter dropped, markup, comments) wait for the paragraph that follows them
  const before = new Map<number, number[]>()
  let seen = 0
  chunks.forEach((c, k) => {
    if (!c.sigs.length) before.set(seen, [...(before.get(seen) ?? []), k])
    seen += c.sigs.length
  })
  const eol = /\r\n/.test(source) ? '\r\n' : /\r/.test(source) && !/\n/.test(source) ? '\r' : '\n'
  // block quotes that were edited keep their lines (and so a `> [!NOTE]` line) that came back unchanged
  const quote = chunks.map((c) => (format === 'markdown' ? quoteRows(c) : null))
  /** the paragraphs of each chunk (looked for once each: a file may have thousands of chunks) */
  const of: number[][] = chunks.map(() => [])
  owner.forEach((k, i) => of[k].push(i))
  const first = of.map((mine) => mine[0] ?? -1)
  // where the file and the document have as many paragraphs between two that came back, each stands for the one in its
  // turn: the document's for a paragraph of the file, and the file's for one of the document
  const stands = Int32Array.from(at)
  const turn = new Int32Array(units.length).fill(-1)
  for (let j = 0, i = 0; j <= units.length; j++) {
    if (j < units.length && m[j] < 0) continue
    const end = j < units.length ? m[j] : a.length
    let from = j
    while (from > 0 && m[from - 1] < 0) from--
    if (end - i === j - from)
      for (let x = 0; x < j - from; x++) {
        stands[i + x] = from + x
        turn[from + x] = i + x
      }
    i = end + 1
  }
  /** a list item new to the file, or out of its turn */
  const added = (j: number) => {
    const u = units[j]
    return !!u && m[j] < 0 && turn[j] < 0 && u.b.t === 'p' && !!u.b.marker
  }
  // a list of which only text was edited is taken as it stands, its edited lines written: as if it had come back
  if (format === 'markdown')
    chunks.forEach((c, k) => {
      const mine = of[k]
      if (quote[k] || mine.every((i) => matched[i])) return
      const from = stands[mine[0]]
      if (from < 0 || mine.some((i, x) => stands[i] !== from + x) || added(from - 1) || added(from + mine.length)) return
      const now = mine.map((i, x) => {
        const u = units[from + x]
        // (a picture or a note mark is not in the signature)
        return { ...u, edited: m[from + x] !== i || (u.b.t === 'p' && u.b.runs.some((r) => r.t !== 'text' && !(r.t === 'ref' && r.math))) }
      })
      const text = relisted(c, now, write)
      if (text === null) return
      c.text = text
      mine.forEach((i, x) => {
        m[from + x] = i
        matched[i] = 1
        at[i] = from + x
      })
    })
  // a chunk is kept when all its paragraphs came back, one after the other
  const keep = chunks.map((_, k) => {
    const mine = of[k]
    return mine.every((i, x) => matched[i] && (x === 0 || at[i] === at[mine[x - 1]] + 1))
  })
  const rowDone = new Set<number>()
  // the row of paragraph `i` of a quote chunk (its `>` lines before it first), `line`: what stands for it, null: it is gone
  const row = (i: number, line: string | null) => {
    if (rowDone.has(i)) return
    rowDone.add(i)
    const k = owner[i]
    const text = quote[k]!.rows[i - first[k]].pre + (line ?? '')
    if (text) parts.push({ v: text })
    // the quote's last paragraph: what follows it in the chunk (blank lines before the next block) comes now
    if (i === first[k] + quote[k]!.rows.length - 1 && quote[k]!.tail) parts.push({ v: quote[k]!.tail })
  }
  const parts: ({ v: string } | { b: Block[] })[] = []
  const done = new Set<number>()
  const glue = (i: number) => {
    for (const k of before.get(i) ?? []) parts.push({ v: chunks[k].text })
    before.delete(i)
  }
  const add = (b: Block) => {
    const last = parts[parts.length - 1]
    if (last && 'b' in last) last.b.push(b)
    else parts.push({ b: [b] })
  }
  let ai = 0
  let bj = 0
  glue(0)
  while (ai < a.length || bj < units.length) {
    if (bj < units.length && m[bj] < 0) {
      // the next line of the quote, edited too, takes its own line of the file
      if (rowDone.has(ai) && turn[bj] === ai + 1 && owner[ai + 1] === owner[ai]) ai++
      // an edited paragraph where one of a block quote was: still a line of it. One that has no line of its own is
      // written as any new paragraph (it used to be left out)
      if (ai < a.length && !matched[ai] && quote[owner[ai]] && !keep[owner[ai]] && !rowDone.has(ai)) row(ai, quoted(units[bj++].b, write, eol))
      else add(units[bj++].b)
    } else if (ai < a.length && !matched[ai]) {
      if (quote[owner[ai]] && !keep[owner[ai]]) row(ai, null)
      glue(++ai)
    } else if (ai < a.length && bj < units.length) {
      const k = owner[ai]
      if (keep[k]) {
        if (!done.has(k)) parts.push({ v: chunks[k].text })
        done.add(k)
      } else if (quote[k]) {
        row(ai, quote[k]!.rows[ai - first[k]].line)
      } else add(units[bj].b)
      glue(++ai)
      bj++
    } else break
  }
  for (const i of [...before.keys()]) glue(i)
  let out = ''
  // (its last characters: reading them off the whole text each time takes time in proportion to the text)
  let end = ''
  const emit = (t: string) => {
    out += t
    end = (end + t.slice(-4)).slice(-4)
  }
  for (const p of parts) {
    let t = 'v' in p ? p.v : write(p.b).replace(/\r?\n/g, eol)
    if ('b' in p) {
      t = t.replace(/\s+$/, '') + eol + (format === 'markdown' ? eol : '')
      // a written block follows a kept one that ends without its line break
      if (out && !/(\r\n|\r|\n)$/.test(end)) emit(eol)
      if (out && format === 'markdown' && !/(\r\n|\r|\n)(\r\n|\r|\n)$/.test(end)) emit(eol)
    } else if (out && !/(\r\n|\r|\n)$/.test(end) && /^\S/.test(t) && format === 'markdown') emit(eol + eol)
    emit(t)
  }
  // the file ends as it did: one line break, or none
  const last = parts[parts.length - 1]
  if (last && 'b' in last) out = out.replace(/(\r\n|\r|\n)+$/, /(\r\n|\r|\n)$/.test(source) ? eol : '')
  return out
}
