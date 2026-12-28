/**
 * An HTML file saved after it was edited as a document. The document model holds only what the importer understands
 * (paragraphs of formatted runs), so writing the file from the model alone drops the rest. Instead the source is cut
 * into chunks, each knowing the paragraphs it imported as; the edited document is aligned with the imported paragraphs,
 * a chunk whose paragraphs all came back unchanged is kept verbatim, and only what was edited is written from the model.
 * (A Markdown file has a save of its own: see markdown/save.ts.)
 */
import type { Block, Inline, Paragraph, TexMath } from './docx/types'
import type { ImportPara } from './convert'
import { htmlParas } from './plain'
import { matchItems } from './textfile'

/** the text of a code block as it reads (tracked deletions and hidden text left out) */
export const codeText = (runs: Inline[]) => runs.map((r) => (r.t === 'text' && !r.s.vanish && r.tc?.k !== 'del' ? r.text : '')).join('')

const MONO = /courier|mono|consolas|menlo|fira code|source code/i
const ORDERED = /^[\da-zA-Z]{1,4}[.)]$/

interface Part {
  key: string
  text: string
}

/** a text as the document holds it: without the control characters XML has no place for */
const held = (text: string) => text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\uFFFE\uFFFF]/g, '')

/** runs of equal look as one, whitespace taking the look of what is before it; '' when there is no text */
function runsKey(parts: { key: string; text: string }[], lookless: boolean): string {
  const out: Part[] = []
  for (const { key, text } of parts) {
    // (the address of a link is in the key)
    const p = { key: held(key), text: held(text) }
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
const codeSig = (lang: string, text: string) => `CODE|${held(lang)}|${held(text)}`

/** what the paragraph reads and looks like, for telling an edited one from one that came back as imported */
function importSig(p: ImportPara): string {
  if (p.image) return 'IMG'
  if (p.code !== undefined) return codeSig(p.code, p.runs.map((r) => r.text).join(''))
  const link = (r: { href?: string }) => (r.href ? 'a' + r.href : '')
  const parts = p.runs.map((r) => {
    if (r.math) return mathPart(r.math)
    const s = r.set ?? {}
    const href = link(r)
    const key = [s.b ? 'b' : '', s.i ? 'i' : '', s.strike ? 's' : '', !href && s.u && s.u !== 'none' ? 'u' : '', s.font && MONO.test(s.font) ? 'c' : '', href, !href && s.color ? 'k' + norm(s.color) : '', s.hl ? 'h' + norm(s.hl) : ''].join('')
    return { key, text: r.text }
  })
  // (the looks of a heading are not told apart)
  const text = runsKey(parts, !!p.heading)
  return text ? `${p.heading ?? 0}|${p.list ?? ''}|${text}` : ''
}

function blockSig(b: Block): string {
  if (b.t !== 'p') return 'TABLE' + Math.random()
  const p: Paragraph = b
  if (p.code !== undefined) return codeSig(p.code, codeText(p.runs))
  const lvl = p.ps.outline
  const heading = lvl !== undefined && lvl < 6
  const list = p.marker ? (ORDERED.test(p.marker.text.trim()) ? 'number' : 'bullet') : ''
  const parts: { key: string; text: string }[] = []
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
    const key = [s.b ? 'b' : '', s.i ? 'i' : '', s.strike || s.dstrike ? 's' : '', !href && s.u && s.u !== 'none' ? 'u' : '', s.font && MONO.test(s.font) ? 'c' : '', href, !href && s.color && s.color !== 'auto' ? 'k' + norm(s.color) : '', s.hl && s.hl !== 'none' ? 'h' + norm(s.hl) : ''].join('')
    parts.push({ key, text: r.text })
  }
  if (img && !parts.length) return 'IMG'
  const text = runsKey(parts, heading)
  return text ? `${heading ? lvl + 1 : 0}|${list}|${text}` : ''
}

// ---------------------------------------------------------------- chunks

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

// ---------------------------------------------------------------- merge

interface Chunk {
  text: string
  /** the paragraphs it imports as (signatures) */
  sigs: string[]
}

function chunked(src: string): Chunk[] | null {
  const sigsOf = (t: string) => htmlParas(t, false).map(importSig).filter(Boolean)
  const whole = sigsOf(src)
  for (const texts of [htmlChunks(src, true), htmlChunks(src, false)]) {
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

/** what two lists have in common, in order: for each of `b` the index in `a` it pairs with (-1: none). The most there is, but for very long lists */
function align(a: string[], b: string[]): Int32Array {
  const m = new Int32Array(b.length).fill(-1)
  let lo = 0
  while (lo < a.length && lo < b.length && a[lo] === b[lo]) m[lo] = lo, lo++
  let ea = a.length
  let eb = b.length
  while (ea > lo && eb > lo && a[ea - 1] === b[eb - 1]) ea--, eb--, m[eb] = ea
  const n = ea - lo
  const k = eb - lo
  if (n * k > 4e6) {
    matchItems(a.slice(lo, ea), b.slice(lo, eb)).forEach((i, j) => i >= 0 && (m[lo + j] = lo + i))
    return m
  }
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
 * The file's text after the document was edited: what came back unchanged as it was in `source`, the rest written by
 * `write` from the edited blocks. null when the source cannot be told apart that way (the caller then writes the
 * whole file from the model).
 */
export function mergeSource(source: string, blocks: Block[], write: (blocks: Block[]) => string): string | null {
  const chunks = chunked(source)
  if (!chunks) return null
  const a: string[] = []
  const owner: number[] = []
  chunks.forEach((c, k) =>
    c.sigs.forEach((s) => {
      a.push(s)
      owner.push(k)
    }),
  )
  const units = blocks.map((b) => ({ b, sig: blockSig(b) })).filter((u) => u.sig)
  const m = align(a, units.map((u) => u.sig))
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
  /** the paragraphs of each chunk (looked for once each: a file may have thousands of chunks) */
  const of: number[][] = chunks.map(() => [])
  owner.forEach((k, i) => of[k].push(i))
  // a chunk is kept when all its paragraphs came back, one after the other
  const keep = chunks.map((_, k) => {
    const mine = of[k]
    return mine.every((i, x) => matched[i] && (x === 0 || at[i] === at[mine[x - 1]] + 1))
  })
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
      add(units[bj++].b)
    } else if (ai < a.length && !matched[ai]) {
      glue(++ai)
    } else if (ai < a.length && bj < units.length) {
      const k = owner[ai]
      if (keep[k]) {
        if (!done.has(k)) parts.push({ v: chunks[k].text })
        done.add(k)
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
      t = t.replace(/\s+$/, '') + eol
      // a written block follows a kept one that ends without its line break
      if (out && !/(\r\n|\r|\n)$/.test(end)) emit(eol)
    }
    emit(t)
  }
  // the file ends as it did: one line break, or none
  const last = parts[parts.length - 1]
  if (last && 'b' in last) out = out.replace(/(\r\n|\r|\n)+$/, /(\r\n|\r|\n)$/.test(source) ? eol : '')
  return out
}
