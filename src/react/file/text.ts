import { cleanAlt, refusedAddress } from '../../core/docx/away'
import { destination } from '../../core/markdown/escape'
import { cssColor } from '../../core/color'
import { awayWords, webAddress } from '../../core/docx/away'
import { formatNumber } from '../../core/docx/numbering'
import type { Block, Inline, Paragraph, RunStyle, Table, TableCell } from '../../core/docx/types'
import { findMath, mathSource } from '../../core/math/scan'
import { texMathml } from '../../core/math/tex'
import { codeText } from '../../core/plainmerge'
import type { SlideEl, SlideModel, TextBody } from '../../core/pptx/types'
import { safeHref } from '../../core/url'
import { dict } from '../../core/dict'
import { gapsOf } from '../docx/tables'
import { resolveMarks, wholeDeleted } from '../docx/track'

// ---------------------------------------------------------------- DOCX

/** text as it reads with its tracked changes accepted: deleted text is left out; a TeX formula is its source */
const plain = (runs: Inline[]) =>
  runs.map((r) => (r.t === 'text' || r.t === 'ref' ? (r.s.vanish || r.tc?.k === 'del' ? '' : r.t === 'ref' && r.math ? mathSource(r.math) : r.text) : r.t === 'img' && r.away !== undefined && r.tc?.k !== 'del' ? awayWords({ alt: r.alt, away: r.away }) : '')).join('')

/**
 * What a download reads of a document: the plain text, the Markdown and the web page are written from this one walk,
 * of the body, of table cells at any depth and of text boxes. They differ in how they spell a thing, not in what
 * they find.
 */
type Item =
  | { t: 'p'; p: Paragraph }
  /** consecutive code paragraphs of one language: one block */
  | { t: 'code'; lang: string; paras: Paragraph[] }
  | { t: 'tbl'; rows: Cell[][] }

interface Cell {
  colSpan: number
  rowSpan: number
  items: Item[]
  /** the cell of the document */
  of: TableCell
}

/** `blocks` with the paragraphs a tracked deletion of their marks joins, as it reads accepted */
function joined(blocks: Block[]): Block[] {
  if (!blocks.some((b) => b.t === 'p' && b.end?.k === 'del')) return blocks
  const out: Block[] = []
  let run: Paragraph[] = []
  const flush = () => {
    out.push(...resolveMarks(run, (i) => run[i].end!.k === 'del', true, (a, b, runs) => ({ ...a, runs, end: b.end }), (i) => wholeDeleted(run, i)))
    run = []
  }
  for (const b of blocks) {
    if (b.t === 'p') run.push(b)
    else {
      flush()
      out.push(b)
    }
  }
  flush()
  return out
}

/**
 * `inCell`: a cell's code paragraphs are paragraphs like its others, written with all they hold (links, footnote
 * numbers, formulas, pictures), which a block of code takes none of.
 */
function walk(blocks: Block[], out: Item[] = [], inCell = false): Item[] {
  /** the code block the next paragraph may still belong to */
  let code = null as Extract<Item, { t: 'code' }> | null
  for (const b of joined(blocks)) {
    if (b.t === 'tbl') {
      const rows = liveRows(b).map((r) => r.map((c) => ({ colSpan: c.colSpan, rowSpan: c.rowSpan, items: walk(c.blocks, [], true), of: c })))
      if (rows.length) out.push({ t: 'tbl', rows })
    }
    if (b.t !== 'p') {
      code = null
      continue
    }
    const boxes = b.runs.flatMap((r) => (r.t === 'box' && r.tc?.k !== 'del' ? [r.blocks] : []))
    // a paragraph that only holds its text box is not a line of its own: the box's paragraphs stand where it does
    if (!boxes.length || b.marker || plain(b.runs) || b.runs.some((r) => r.t === 'img' && r.tc?.k !== 'del')) {
      if (b.code === undefined || inCell) {
        out.push({ t: 'p', p: b })
        code = null
      } else if (code?.lang === b.code) code.paras.push(b)
      else out.push((code = { t: 'code', lang: b.code, paras: [b] }))
    }
    for (const box of boxes) {
      walk(box, out, inCell)
      code = null
    }
  }
  return out
}

/** whether anything in the blocks is still there once the tracked changes are accepted */
const hasLive = (blocks: Block[]): boolean =>
  blocks.some((b) => (b.t === 'p' ? b.runs.some((r) => r.tc?.k !== 'del' && (r.t !== 'text' || !!r.text)) : b.t === 'tbl' && b.rows.some((r) => r.cells.some((c) => hasLive(c.blocks)))))

/** `t` with an empty cell for the columns a row leaves out before its first cell: a row of text has no other way to say it */
function filled(t: Table): Table {
  if (!t.rows.some((r) => r.before)) return t
  const gaps = gapsOf(t)
  return { ...t, rows: t.rows.map((r, i) => (gaps[i].length ? { ...r, before: 0, cells: [...gaps[i].map(([, colSpan]): TableCell => ({ blocks: [], colSpan, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0] })), ...r.cells] } : r)) }
}

/**
 * The cells of a table's rows, without the rows deleted as a tracked change (marked so, and nothing in them that is
 * not: a row whose deletion was rejected keeps the mark). A cell over several rows loses those that are gone.
 */
function liveRows(t: Table): TableCell[][] {
  t = filled(t)
  const gone = t.rows.map((r) => !!r.del && !r.cells.some((c) => hasLive(c.blocks)))
  if (!gone.includes(true)) return t.rows.map((r) => r.cells)
  const out = t.rows.map(() => [] as { at: number; cell: TableCell }[])
  /** how many more rows the cell over each column covers */
  const covered: number[] = []
  t.rows.forEach((row, ri) => {
    const under = covered.map((n) => n > 0)
    let at = 0
    for (const c of row.cells) {
      while (under[at]) at++
      const span = Math.max(1, c.colSpan || 1)
      const down = Math.max(1, c.rowSpan || 1)
      const rows: number[] = []
      for (let k = ri; k < Math.min(t.rows.length, ri + down); k++) if (!gone[k]) rows.push(k)
      if (rows.length) out[rows[0]].push({ at, cell: { ...c, rowSpan: rows.length } })
      for (let k = 0; k < span; k++) covered[at + k] = down
      at += span
    }
    for (let k = 0; k < covered.length; k++) if (covered[k] > 0) covered[k]--
  })
  return out.filter((_, k) => !gone[k]).map((r) => r.sort((a, b) => a.at - b.at).map((x) => x.cell))
}

/** the list a paragraph is an item of, and the number it has there */
interface ListItem {
  bullet: boolean
  /** nesting, from the indent: 0 is the first level */
  depth: number
  /** the marker the document shows */
  label: string
  /** the number and its kind (HTML's `type`), when the marker says nothing but that number: `3.`, `b)`, `iv.` */
  n?: number
  type?: string
  delim: '.' | ')'
}

const TYPES: Record<string, string> = dict({ decimal: '1', lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I' })

function listItem(p: Paragraph): ListItem | null {
  if (!p.marker) return null
  const label = p.marker.text.trim()
  const m = /^([\da-zA-Z]+)([.)])$/.exec(label)
  const bullet = !label || (p.lst ? p.lst === 'bullet' : !/^[\da-zA-Z]{1,4}[.)]$/.test(label))
  const item: ListItem = { bullet, depth: Math.max(0, Math.round(((p.ps.indL ?? 36) - 36) / 36)), label, delim: m?.[2] === ')' ? ')' : '.' }
  if (bullet || !m) return item
  const num = p.marker.num
  if (num) {
    if (TYPES[num.fmt] && formatNumber(num.n, num.fmt) === m[1]) return { ...item, n: num.n, type: TYPES[num.fmt] }
  } else if (/^\d+$/.test(m[1])) return { ...item, n: Number(m[1]), type: '1' }
  return item
}

/**
 * The texts of a table, each in its column: a cell over several columns or rows has its text in the first of them,
 * and the others are there, empty. (Left out, every cell after a merged one stood a column too far left.)
 */
function tableGrid(rows: Cell[][], text: (cell: Cell) => string): string[][] {
  /** rows below the one being read that a cell above still covers, by column */
  const covered: number[] = []
  return rows.map((row) => {
    const line: string[] = []
    const under = () => {
      while (covered[line.length] > 0) {
        covered[line.length]--
        line.push('')
      }
    }
    for (const c of row) {
      under()
      const at = line.length
      const span = Math.max(1, c.colSpan || 1)
      line.push(text(c))
      for (let k = 1; k < span; k++) line.push('')
      if (c.rowSpan > 1) for (let k = 0; k < span; k++) covered[at + k] = c.rowSpan - 1
    }
    under()
    return line
  })
}

/** a paragraph as a line of plain text, its list marker in front */
const textLine = (p: Paragraph) => (p.marker?.text ? p.marker.text + (p.marker.tab ? '\t' : ' ') : '') + plain(p.runs)

/** everything in a cell as one line, the cells of a table inside it in their order */
const cellLine = (items: Item[]): string =>
  items
    .flatMap((i) => (i.t === 'p' ? [textLine(i.p)] : i.t === 'tbl' ? i.rows.flatMap((r) => r.map((c) => cellLine(c.items))) : []))
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim()

/** Plain text: one line per paragraph, list markers kept, table cells separated by tabs. */
export function docxToText(blocks: Block[]): string {
  const out: string[] = []
  for (const i of walk(blocks)) {
    if (i.t === 'p') out.push(textLine(i.p))
    else if (i.t === 'code') out.push(...i.paras.map(textLine))
    else for (const row of tableGrid(i.rows, (c) => cellLine(c.items))) out.push(row.join('\t'))
  }
  return out.join('\n') + '\n'
}

// ---------------------------------------------------------------- DOCX → Markdown

// A document's text is literal: whatever CommonMark could take for markup is escaped, so that it reads back.

/** what a paragraph's line may not start with: a heading, a quote, a list item, a rule */
const LEAD = /^(\s*)(#{1,6}(?=\s|$)|>|[-+*](?=\s|$)|\d+(?=[.)](?:\s|$))|([-*_])(?:\s*\3){2,}\s*$)/

/** (a dollar sign is marked \u0003: escaped or not once the whole paragraph is known, see dollars) */
const mdEsc = (s: string) =>
  s
    .replace(/([\\`*[\]<>~])/g, '\\$1')
    .replace(/&(?=(?:#\d+|#[xX][\da-fA-F]+|[A-Za-z][A-Za-z\d]*);)/g, '\\&')
    // a lone underscore between two word characters is no emphasis mark (snake_case stays as typed); any other one is escaped
    .replace(/_+/g, (run, at: number, all: string) => (run.length === 1 && /\w/.test(all[at - 1] ?? '') && /\w/.test(all[at + 1] ?? '') ? run : run.replace(/_/g, '\\_')))
    .replace(/\$/g, '\u0003')

/**
 * A paragraph's Markdown with its formulas put in (marked \u0004n\u0004) and its dollar signs (\u0003) escaped only when,
 * left as they are, the text would not read back as the same formulas (`costs $5` stays as it is).
 */
function dollars(out: string, maths: string[]): string {
  const put = (s: string) => (maths.length ? s.replace(/\u0004(\d+)\u0004/g, (_, k: string) => maths[Number(k)]) : s)
  if (!out.includes('\u0003')) return put(out)
  const want: [number, number][] = []
  let read = ''
  for (const part of out.split(/(\u0004\d+\u0004)/)) {
    const k = /^\u0004(\d+)\u0004$/.exec(part)
    if (!k) read += part.replace(/\u0003/g, '$')
    else {
      const src = maths[Number(k[1])]
      want.push([read.length, read.length + src.length])
      read += src
    }
  }
  const found = findMath(read)
  const same = found.length === want.length && found.every((f, x) => f.start === want[x][0] && f.end === want[x][1])
  return put(out.replace(/\u0003/g, same ? '$' : '\\$'))
}

/**
 * a line that would read as a heading, quote, list item or rule given its first characters: the first one escaped.
 * `next`: a line after a break, which could also make the line above it a heading or a table's
 */
function mdLead(s: string, lead: RegExp, next = false): string {
  const out = s.replace(lead, (_, sp: string, m: string) => (/^\d/.test(m) ? `${sp}${m}\\` : `${sp}\\${m}`))
  // (a code span whose fence is three backticks or more would open a code block: an empty element stands before it)
  if (/^\s*```/.test(out)) return out.replace('```', '<em></em>```')
  if (!next || out !== s) return out
  const t = s.trim()
  const under = /^(?:=+|-+)$/.test(t) || (/[|:]/.test(t) && /^(?:\|\s*)?:?-+:?(?:\s*\|\s*:?-+:?)*(?:\s*\|)?$/.test(t))
  return under ? s.replace(/^(\s*)/, '$1\\') : s
}

/** a code font: the run is code */
const MONO = /courier|mono|consolas|menlo|fira code|source code/i

/** pictures of a document as data URLs, by part path (see pictureData) */
export type Pictures = Map<string, string>

/** text as a code span: fenced by one more backtick than the longest run inside it */
function codeSpan(text: string): string {
  let n = 0
  for (const m of text.matchAll(/`+/g)) n = Math.max(n, m[0].length)
  const fence = '`'.repeat(n + 1)
  const pad = text.startsWith('`') || text.endsWith('`') ? ' ' : ''
  return `${fence}${pad}${text}${pad}${fence}`
}

/** what a paragraph is made of, as far as Markdown tells looks apart */
type Seg = { t: 'text'; text: string; b: boolean; i: boolean; s: boolean; code: boolean; href?: string } | { t: 'raw'; md: string }

function segments(runs: Inline[], heading: boolean, maths: string[], images?: Pictures): Seg[] {
  const out: Seg[] = []
  for (const r of runs) {
    if (r.tc?.k === 'del') continue
    if (r.t === 'img' && r.away !== undefined) {
      // (an address no picture has goes out as words)
      out.push(refusedAddress(r.away) ? { t: 'raw', md: mdEsc(awayWords({ alt: r.alt, away: r.away })) } : { t: 'raw', md: `![${mdEsc(cleanAlt(r.alt ?? ''))}](${destination(r.away)})` })
      continue
    }
    if (r.t === 'img') {
      if (images?.has(r.target)) out.push({ t: 'raw', md: `![${mdEsc(r.alt ?? '')}](${images.get(r.target)})` })
      continue
    }
    if ((r.t !== 'text' && r.t !== 'ref') || r.s.vanish) continue
    // a TeX formula: as it was written
    if (r.t === 'ref' && r.math) {
      out.push({ t: 'raw', md: `\u0004${maths.push(mathSource(r.math)) - 1}\u0004` })
      continue
    }
    // a script link is exported as its text
    const href = r.t === 'text' && safeHref(r.href) ? r.href : undefined
    const seg: Seg = { t: 'text', text: r.text, b: !!r.s.b && !heading, i: !!r.s.i && !heading, s: !!r.s.strike, code: !!r.s.font && MONO.test(r.s.font), href }
    const last = out[out.length - 1]
    // runs that look alike here are one, however they differ otherwise: no `**a****b**`
    if (last?.t === 'text' && last.b === seg.b && last.i === seg.i && last.s === seg.s && last.code === seg.code && last.href === seg.href) last.text += seg.text
    else out.push(seg)
  }
  return out
}

/** a line break, until the lines are put together */
const BREAK = '\u0005'
const SPACE = /[\s\u0005]/
// (\u0003 and \u0004: a dollar sign and a formula, not put in yet)
const PUNCT = /[\p{P}\p{S}\u0003\u0004]/u

/**
 * Markdown being written: its pieces, and how it ends, which decides how the next piece is written. (Kept as it grows:
 * reading it off the text so far copies the text every time, and a paragraph of thousands of runs took seconds.)
 */
class Out {
  private pieces: string[] = []
  /** the last character */
  last: string
  /** it ends with a `*` or `~` that is a mark, not an escaped character */
  mark = false
  /** how many backslashes it ends with */
  private slashes = 0

  constructor(before = '') {
    this.last = before
  }

  add(s: string) {
    if (!s) return
    this.pieces.push(s)
    this.last = s[s.length - 1]
    const slashesBefore = (end: number) => {
      let n = 0
      while (n < end && s[end - 1 - n] === '\\') n++
      // (the piece is backslashes to its start: those before it count too)
      return n === end ? n + this.slashes : n
    }
    this.mark = (this.last === '*' || this.last === '~') && slashesBefore(s.length - 1) % 2 === 0
    this.slashes = slashesBefore(s.length)
  }

  /** a `!` at its end escaped: a link after it would make it a picture */
  escapeBang() {
    const k = this.pieces.length - 1
    if (this.last !== '!' || k < 0) return
    this.pieces[k] = this.pieces[k].slice(0, -1)
    this.add('\\!')
  }

  toString() {
    return this.pieces.join('')
  }
}

/**
 * One run's text between its marks, the spaces around the words outside them. Where `**`, `*` or `~~` would not be
 * read as marks (inside a word next to punctuation, or against other marks), the elements Markdown allows are used.
 */
function mdText(x: Extract<Seg, { t: 'text' }>, text: string, out: Out, after: string | undefined): string {
  const core = text.trim()
  if (!core) return text
  const lead = text.slice(0, text.indexOf(core[0]))
  const trail = text.slice(text.lastIndexOf(core[core.length - 1]) + 1)
  const body = x.code ? codeSpan(core) : mdEsc(core)
  if (!x.b && !x.i && !x.s) return lead + body + trail
  const before = lead ? ' ' : out.last
  const next = trail ? ' ' : (after ?? '')
  const open = (s: string) => !s || SPACE.test(s)
  const tags =
    ((!open(before) && !PUNCT.test(before) && PUNCT.test(body[0])) ||
      (!open(next) && !PUNCT.test(next) && PUNCT.test(body[body.length - 1])) ||
      // (marks against marks, and `*` after a word, would be read otherwise)
      (!lead && out.mark) ||
      (x.i && !x.b && !x.s && /\w/.test(before)))
  if (tags) {
    let h = body
    if (x.i) h = `<em>${h}</em>`
    if (x.b) h = `<strong>${h}</strong>`
    if (x.s) h = `<del>${h}</del>`
    return lead + h + trail
  }
  const mark = (x.b ? '**' : '') + (x.i ? '*' : '')
  const strike = x.s ? '~~' : ''
  return `${lead}${strike}${mark}${body}${mark}${strike}${trail}`
}

/** the first character of what follows `segs[k]`, as far as a mark before it minds */
function following(segs: Seg[], k: number): string | undefined {
  const n = segs[k + 1]
  if (!n) return undefined
  return n.t === 'text' && !n.b && !n.i && !n.s && !n.code && !n.href ? n.text[0] : '.'
}

/** segments as Markdown; `before`: the character they stand after */
function mdSegs(segs: Seg[], before = ''): string {
  const out = new Out(before)
  for (let k = 0; k < segs.length; k++) {
    const x = segs[k]
    if (x.t === 'raw') {
      out.add(x.md)
      continue
    }
    if (x.href) {
      // a link spans the consecutive runs with the same target, each keeping its look (bold, italic) inside the brackets
      const inner: Seg[] = []
      for (; k < segs.length; k++) {
        const y = segs[k]
        if (y.t !== 'text' || y.href !== x.href) break
        inner.push({ ...y, href: undefined })
      }
      k--
      out.escapeBang()
      out.add(`[${mdSegs(inner, '[')}](${x.href.replace(/[()\s]/g, encodeURIComponent)})`)
      continue
    }
    const lines = x.text.replace(/\t/g, ' ').split('\n')
    lines.forEach((line, i) => {
      if (i) out.add(BREAK)
      out.add(mdText(x, line, out, i < lines.length - 1 ? ' ' : following(segs, k)))
    })
  }
  return out.toString()
}

/** `heading`: bold is the heading's own look, not emphasis; `images`: pictures written as ![alt](data:…) */
const mdInline = (runs: Inline[], heading: boolean, maths: string[], images?: Pictures) => mdSegs(segments(runs, heading, maths, images))

/** the lines of a paragraph or list item, its breaks written so that they read as breaks */
function mdLines(text: string, indent = ''): string {
  const lines = text.split(BREAK)
  return lines
    .map((l, k) => {
      // (a line after a break is new with the reader that reads breaks, and escaped for it in both)
      // (a first line that is a marker alone has no space after it: before a break it is escaped all the same, or it is lost)
      const line = k ? mdLead(l.trimStart(), LEAD, true) : mdLead(l, LEAD)
      const end = k === lines.length - 1
      // an empty line would end the paragraph: a backslash alone is a break too
      return (k ? indent : '') + (end ? line : line.trim() ? `${line.trimEnd()}  ` : '\\')
    })
    .join('\n')
}

/** breaks at the ends of a paragraph, and the spaces there, are not text */
function trimBreaks(s: string): string {
  // (by hand: a pattern anchored at the end is tried from every space of a long run of them)
  let a = 0
  let b = s.length
  while (a < b && SPACE.test(s[a])) a++
  while (b > a && SPACE.test(s[b - 1])) b--
  return s.slice(a, b)
}

/** everything in a cell on its one line; a table inside it is its cells in their order */
function mdCell(items: Item[], maths: string[], images?: Pictures): string {
  const one = (p: Paragraph) => {
    const list = listItem(p)
    // (a list cannot stand in a cell: its marker is text)
    return (list?.label ? `${mdEsc(list.label)} ` : '') + trimBreaks(mdInline(p.runs, false, maths, images))
  }
  return items
    .flatMap((i) => (i.t === 'p' ? [one(i.p)] : i.t === 'tbl' ? i.rows.flatMap((r) => r.map((c) => mdCell(c.items, maths, images))) : []))
    .filter(Boolean)
    .join(' ')
    .replace(/[\s\u0005]+/g, ' ')
    .trim()
}

function mdTable(rows: Cell[][], images?: Pictures): string {
  const grid = tableGrid(rows, (c) => {
    const maths: string[] = []
    const text = mdCell(c.items, maths, images)
    // (the | that would end the cell escaped, in code too: the table is read before what is in it)
    const cell = dollars(text, maths.map((m) => m.replace(/\s+/g, (space) => (space.includes('\n') ? ' ' : space)).replace(/\|/g, '\\|')))
    // (a bar with a backslash of its own before it is escaped already)
    return cell.replace(/\\[\s\S]|\|/g, (m) => (m === '|' ? '\\|' : m))
  }).map((r) => r.map((c) => c || ' '))
  const n = Math.max(...grid.map((r) => r.length))
  const line = (r: string[]) => `| ${Array.from({ length: n }, (_, k) => r[k] ?? ' ').join(' | ')} |`
  return [line(grid[0]), `|${' --- |'.repeat(n)}`, ...grid.slice(1).map(line)].join('\n')
}

/** a fenced code block, its fence longer than any run of backticks that starts a line of the code */
export function mdFence(lang: string, code: string): string {
  let n = 3
  for (const m of code.matchAll(/^[ \t]*(`{3,})/gm)) n = Math.max(n, m[1].length + 1)
  const f = '`'.repeat(n)
  return `${f}${lang}\n${code}${code ? '\n' : ''}${f}`
}

/** headings are the outline levels 0-5 */
const headingOf = (p: Paragraph) => (p.ps.outline !== undefined && p.ps.outline < 6 ? p.ps.outline + 1 : 0)

/**
 * Markdown: headings (outline levels), lists, bold / italic / strike, links, tables, pictures (as data URLs when given),
 * code blocks (fenced, with their language, the code as it is).
 *
 * `saved`: what is written is a chunk of a file, whose lists are numbered every number `1.`, any other marker a
 * bullet. (A `.md` file is saved by `saveMarkdown`, not by this.)
 */
export function docxToMarkdown(blocks: Block[], images?: Pictures, { saved = false } = {}): string {
  const out: string[] = []
  let prevList = false
  /** the lists open at each depth: where their markers stand, how many are around, and the number and delimiter of the last item */
  let lists: ({ indent: number; width: number; nest: number; n?: number; delim?: string } | undefined)[] = []
  // code blocks wait in `codes` until the blank lines between blocks are made even: their own blank lines stay
  const codes: string[] = []
  for (const i of walk(blocks)) {
    if (i.t !== 'p') {
      // (a block right after a list is set off from it, or it reads as more of the last item)
      if (prevList) out.push('')
      if (i.t === 'code') {
        out.push(`\u0000${codes.push(mdFence(i.lang, i.paras.map((p) => codeText(p.runs)).join('\n'))) - 1}\u0000`, '')
      } else out.push(mdTable(i.rows, images), '')
      prevList = false
      lists = []
      continue
    }
    const b = i.p
    const level = headingOf(b)
    const maths: string[] = []
    const text = trimBreaks(mdInline(b.runs, !!level, maths, images))
    const list = listItem(b)
    // a numbered heading stays a heading, its number in front as text
    if (list && !level) {
      const { depth } = list
      if (!prevList) lists = []
      // (the item above it is the nearest of a lower level: levels may be left out, and a list may start on any. With
      // none it stands at the margin, as four spaces there are a code block)
      const parent = lists.slice(0, depth).filter(Boolean).at(-1)
      const nest = parent ? parent.nest + 1 : 0
      const indent = parent ? parent.indent + Math.max(3, parent.width) : 0
      // Markdown numbers in digits only. Letters and roman numerals under a numbered list are how nested numbers are
      // shown anyway (and how a Markdown file opened here numbers them); any other marker is written as it reads
      const usual = list.type === '1' || (list.delim === '.' && nest > 0 && list.type === (nest % 3 === 1 ? 'a' : nest % 3 === 2 ? 'i' : '1'))
      const n = !saved && !list.bullet && usual ? list.n : undefined
      // (one of a deeper level that stands there is the same list to Markdown)
      const open = lists.slice(depth).find((l) => l?.indent === indent)
      let delim: string = list.delim
      if (n !== undefined && open?.n !== undefined) {
        delim = open.delim!
        // a number that does not follow on: a new list (another delimiter, and a blank line)
        if (n !== open.n + 1) {
          delim = delim === '.' ? ')' : '.'
          out.push('')
        }
      }
      const one = saved && /^[\da-zA-Z]{1,4}[.)]$/.test(list.label)
      const marker = one ? '1.' : n !== undefined ? `${n}${delim}` : '-'
      const label = !saved && n === undefined && !list.bullet ? `${mdEsc(list.label)} ` : ''
      if (!prevList && out.length && out[out.length - 1] !== '') out.push('')
      lists.length = depth
      lists[depth] = { indent, width: marker.length + 1, nest, n, delim }
      let item = mdLines(label + text, ' '.repeat(indent + marker.length + 1))
      // (`- --` is a rule, not an item of two dashes)
      if (marker === '-' && /^-[ -]*-[ \t]*(?:\n|$)/.test(item)) item = `\\${item}`
      out.push(`${' '.repeat(indent)}${marker} ${dollars(item, maths)}`)
      prevList = true
      continue
    }
    if (prevList) out.push('')
    prevList = false
    lists = []
    const label = level && list?.label ? `${mdEsc(list.label)} ` : ''
    if (!text && !label) continue
    if (level) {
      // one line, and a `#` at its end is its text, not the closing of the heading
      const line = (label + text)
        .split(BREAK)
        .map((l) => l.trim())
        .filter(Boolean)
        .join(' ')
      out.push(`${'#'.repeat(level)} ${dollars(line.replace(/(^|\s)(#+)$/, '$1\\$2'), maths)}`, '')
    } else out.push(dollars(mdLines(text), maths), '')
  }
  return (
    out
      .join('\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim()
      .replace(/\u0000(\d+)\u0000/g, (_, k: string) => codes[Number(k)]) + '\n'
  )
}

// ---------------------------------------------------------------- DOCX → HTML

const hEsc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/**
 * one run's text with its formatting as elements; a heading's bold and color and a link's color and underline are
 * the look of the heading / link itself, not formatting of the text
 */
function styled(text: string, s: RunStyle, heading: boolean, file: boolean, link = false): string {
  let h = hEsc(text).replace(/\n/g, '<br>')
  // tabs and runs of spaces, which a browser would show as one space
  if (!file && /\t| {2}/.test(text)) h = `<span style="white-space:pre-wrap">${h}</span>`
  if (!text.trim()) return h
  if (s.font && MONO.test(s.font)) h = `<code>${h}</code>`
  if (s.b && !heading) h = `<strong>${h}</strong>`
  if (s.i) h = `<em>${h}</em>`
  if (s.u && s.u !== 'none' && !link) h = `<u>${h}</u>`
  if (s.strike || s.dstrike) h = `<s>${h}</s>`
  if (s.va === 'sup') h = `<sup>${h}</sup>`
  else if (s.va === 'sub') h = `<sub>${h}</sub>`
  // into a style attribute of the page written out: colors only (the text of anything else would be markup there)
  const color = cssColor(s.color)
  const hl = cssColor(s.hl)
  const css = [
    color && color !== 'auto' && !heading && !link ? `color:${color}` : '',
    hl && hl !== 'none' ? `background:${hl}` : '',
    !file && s.caps ? 'text-transform:uppercase' : !file && s.smallCaps ? 'font-variant:small-caps' : '',
  ]
    .filter(Boolean)
    .join(';')
  return css ? `<span style="${css}">${h}</span>` : h
}

/** consecutive text runs alike (same look, link and tracking) as one, so a word does not come out as three <strong>s */
function merged(runs: Inline[]): Inline[] {
  const out: Inline[] = []
  for (const r of runs) {
    const last = out[out.length - 1]
    if (r.t === 'text' && last?.t === 'text' && last.href === r.href && last.tc?.k === r.tc?.k && JSON.stringify(last.s) === JSON.stringify(r.s) && last.mk === r.mk) out[out.length - 1] = { ...last, text: last.text + r.text }
    else out.push(r)
  }
  return out
}

/** on the clipboard of a document read from Markdown, a run keeps which constructs of the file it shows (see `Run.mk`) */
const tagged = (html: string, r: Inline, clipboard: boolean) => (clipboard && r.t === 'text' && r.mk ? `<span data-oe-mk="${hEsc(r.mk)}">${html}</span>` : html)

function htmlInline(runs: Inline[], heading = false, images?: Pictures, file = false, clipboard = false): string {
  let out = ''
  let i = 0
  runs = merged(runs)
  while (i < runs.length) {
    const r = runs[i++]
    if (r.tc?.k === 'del') continue
    // (not in the document: its words, linked where it is of the web, so that nothing is fetched by who opens this; on
    // the clipboard it says what it is, for a Markdown file it is pasted into)
    if (r.t === 'img' && r.away !== undefined) {
      const to = safeHref(r.href) ? r.href : webAddress(r.away)
      const words = hEsc(awayWords({ alt: r.alt, away: r.away }))
      const own = clipboard
        ? `<span data-oe-pic="${hEsc(r.away)}" data-oe-alt="${hEsc(r.alt ?? '')}"${r.href ? ' data-oe-linked' : ''}${r.mk ? ` data-oe-mk="${hEsc(r.mk)}"` : ''}>${words}</span>`
        : words
      out += to ? `<a href="${hEsc(to)}">${own}</a>` : own
      continue
    }
    if (r.t === 'img') {
      // (on the clipboard of the editor, a picture of the document has its key, see docx/own-pictures.ts, and for
      // other programs its `data:` address where the editor had one to give)
      const { own, data } = clipboard ? (r as { own?: string; data?: string }) : {}
      const url = own ? data : images?.get(r.target)
      if (!url && !own) continue
      const img = `<img${own ? ` data-oe-own="${hEsc(own)}"` : ''}${url ? ` src="${url}"` : ''} alt="${hEsc(r.alt ?? '')}" width="${Math.round((r.w * 96) / 72)}" height="${Math.round((r.h * 96) / 72)}">`
      out += safeHref(r.href) ? `<a href="${hEsc(r.href!)}">${img}</a>` : img
      continue
    }
    // a TeX formula: MathML, the TeX in an annotation
    if (r.t === 'ref' && r.math) {
      out += texMathml(r.math.tex, r.math.delim === '$$')
      continue
    }
    if (r.t !== 'text' && r.t !== 'ref') continue
    if (r.s.vanish) continue
    if (r.t === 'text' && safeHref(r.href)) {
      // a link spans the consecutive runs with the same target
      const href = r.href!
      let inner = tagged(styled(r.text, r.s, heading, file, true), r, clipboard)
      while (i < runs.length && runs[i].t === 'text' && (runs[i] as { href?: string }).href === href) {
        const x = runs[i++] as Inline & { t: 'text' }
        if (x.tc?.k !== 'del' && !x.s.vanish) inner += tagged(styled(x.text, x.s, heading, file, true), x, clipboard)
      }
      out += `<a href="${hEsc(href)}">${inner}</a>`
      continue
    }
    out += tagged(styled(r.text, r.s, heading, file), r, clipboard)
  }
  return out
}

/**
 * What is written after the text of a block: a line break that ends it is followed by an empty line in a document, in
 * HTML only when another one follows.
 */
function lastLine(runs: Inline[]): string {
  for (let i = runs.length - 1; i >= 0; i--) {
    const r = runs[i]
    if (r.tc?.k === 'del' || (r.t !== 'text' && r.t !== 'ref' && r.t !== 'img') || (r.t === 'text' && (r.s.vanish || !r.text))) continue
    return r.t === 'text' && r.text.endsWith('\n') ? '<br>' : ''
  }
  return ''
}

/** an empty line: a paragraph with nothing in it but its mark (not one whose text is deleted or hidden, nor one that holds a break or a picture) */
const blankLine = (p: Paragraph): boolean => p.runs.every((r) => r.t === 'text' && !r.tc && !r.s.vanish && !r.text.trim())

const HTML_CSS =
  'body{max-width:48em;margin:2em auto;padding:0 1em;font:16px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:#222}' +
  'table{border-collapse:collapse}td{border:1px solid #ccc;padding:4px 8px;vertical-align:top}img{max-width:100%;height:auto}' +
  'code{font-family:ui-monospace,Menlo,Consolas,monospace;background:#f3f3f3;padding:0 .2em}pre{background:#f3f3f3;padding:.6em .8em;overflow:auto}pre code{padding:0}' +
  // MathML table columns in browsers that read only CSS for them (Chromium)
  'mtd[columnalign=left]{text-align:left}mtd[columnalign=right]{text-align:right}mtable[columnspacing="0em 2em"]>mtr>mtd{padding-left:0;padding-right:0}' +
  'mtable[columnspacing="0em 2em"]>mtr>mtd[columnalign=right]:not(:first-child){padding-left:2em}merror{border:0;background:none;color:#a33;font-family:ui-monospace,Menlo,Consolas,monospace}'

/**
 * A web page of the document: headings (outline levels), paragraphs, nested lists, bold / italic / underline / strike,
 * links and the places they go to, code, colors, tables, pictures (as data URLs when given). The text reads with its
 * tracked changes accepted. `lang`: the language the document says its text is in.
 */
export function docxToHtml(blocks: Block[], opts: { title?: string; images?: Pictures; lang?: string } = {}): string {
  return (
    `<!doctype html>\n<html${opts.lang ? ` lang="${hEsc(opts.lang)}"` : ''}><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">` +
    `<title>${hEsc(opts.title ?? '')}</title>\n<style>${HTML_CSS}</style></head>\n<body>\n${docxBodyHtml(blocks, opts.images)}\n</body></html>\n`
  )
}

/**
 * What the elements are for. A `page` (a download) says all the document shows. The `clipboard` is a page whose
 * markers written as text are marked, so that pasting does not take them for text (see htmlToParas). A `file` is what
 * goes into a `.html` file written back (a table made in the editor): it has what the reader of such a file reads back
 * and nothing more (no numbering of its lists, no alignment, spacing or capitals).
 */
export type HtmlForm = 'page' | 'clipboard' | 'file'

interface HtmlCtx {
  images?: Pictures
  as: HtmlForm
  /** bookmarks written so far: an id is once in a page */
  ids: Set<string>
}

/** the places of a paragraph that links go to */
function anchors(p: Paragraph, ctx: HtmlCtx): string {
  let out = ''
  for (const name of (ctx.as === 'file' ? [] : p.bm) ?? []) {
    if (ctx.ids.has(name)) continue
    ctx.ids.add(name)
    out += `<a id="${hEsc(name)}"></a>`
  }
  return out
}

const dirOf = (p: Paragraph, ctx: HtmlCtx) => (p.ps.bidi && ctx.as !== 'file' ? ' dir="rtl"' : '')

// scattered text has no CSS keyword: justified, with its last line stretched
const alignCss = (p: Paragraph, ctx: HtmlCtx) =>
  // (left is said only where the direction written would put the text on the right)
  p.ps.align === 'center' || p.ps.align === 'right' || (p.ps.align === 'justify' && ctx.as !== 'file') || (p.ps.align === 'left' && !!dirOf(p, ctx))
    ? `text-align:${p.ps.align}`
    : p.ps.align === 'distribute'
      ? 'text-align:justify;text-align-last:justify'
      : ''

const styleAttr = (css: string) => (css ? ` style="${css}"` : '')

/** a marker that no element of HTML shows by itself */
const markerText = (label: string, ctx: HtmlCtx) => (ctx.as === 'clipboard' ? `<span style="mso-list:Ignore">${hEsc(label)} </span>` : `${hEsc(label)} `)

function htmlCell(c: Cell, ctx: HtmlCtx): string {
  let span = `${c.colSpan > 1 ? ` colspan="${c.colSpan}"` : ''}${c.rowSpan > 1 ? ` rowspan="${c.rowSpan}"` : ''}`
  // (another program has no style sheet for them: the cell says its fill and its lines)
  const lines = ctx.as === 'clipboard' ? (['top', 'right', 'bottom', 'left'] as const).flatMap((side) => (c.of.borders[side[0] as 't'] ? [`border-${side}:${hEsc(c.of.borders[side[0] as 't']!)}`] : [])).join(';') : ''
  if (ctx.as === 'clipboard' && c.of.shd) span += ` bgcolor="${hEsc(cssColor(c.of.shd) ?? '')}"`
  const paras = c.items.flatMap((i) => (i.t === 'p' ? [i.p] : []))
  /** the paragraphs that show something, and the empty lines between them */
  const shown = (all: { p: Paragraph; h: string }[]) => {
    const has = all.map((x) => !!x.h)
    const [first, last] = [has.indexOf(true), has.lastIndexOf(true)]
    return all.filter((x, i) => x.h || (i > first && i < last && blankLine(x.p)))
  }
  // (a saved file's cell is its paragraphs as lines)
  if (ctx.as === 'file') {
    const all = shown(paras.map((p) => ({ p, h: htmlInline(p.runs, false, ctx.images, true).trim() })))
    return `<td${span}>${all.map((x) => x.h).join('<br>')}${lastLine(all[all.length - 1]?.p.runs ?? [])}</td>`
  }
  // paragraphs alone are lines of the cell; with a list, a heading, code or a table in it, it is written like the body
  if (paras.length < c.items.length || paras.some((p) => p.marker || headingOf(p))) return `<td${span}${styleAttr(lines)}>${htmlBlocks(c.items, ctx)}</td>`
  const texts = shown(paras.map((p) => ({ p, h: anchors(p, ctx) + htmlInline(p.runs, false, ctx.images, false, ctx.as === 'clipboard').trim() })))
  // what they have in common is the cell's
  const same = (f: (p: Paragraph, ctx: HtmlCtx) => string) => (texts.length && texts.every((x) => f(x.p, ctx) === f(texts[0].p, ctx)) ? f(texts[0].p, ctx) : undefined)
  const align = same(alignCss)
  const dir = same(dirOf)
  const own = texts.map(({ p }) => `${dir === undefined ? dirOf(p, ctx) : ''}${align === undefined ? styleAttr(alignCss(p, ctx)) : ''}`)
  const inner = texts.map(({ p, h }, i) => {
    // (its paragraphs stay apart when they are pasted)
    if (ctx.as === 'clipboard' && texts.length > 1) return `<p${dir === undefined ? dirOf(p, ctx) : ''}${styleAttr(['margin:0', align === undefined ? alignCss(p, ctx) : ''].filter(Boolean).join(';'))}>${h || '<br>'}${lastLine(p.runs)}</p>`
    if (own[i]) return `<div${own[i]}>${h || '<br>'}${lastLine(p.runs)}</div>`
    // (a line ends by itself at a <div> and at the end of the cell)
    return h + (i < texts.length - 1 && !own[i + 1] ? '<br>' : h ? lastLine(p.runs) : '<br>')
  })
  return `<td${span}${dir ?? ''}${styleAttr([align, lines].filter(Boolean).join(';'))}>${inner.join('')}</td>`
}

/** an open list, an <li> open in it */
interface OpenList {
  tag: 'ul' | 'ol'
  /** what makes it one list: its tag, its kind of number */
  key: string
  /** the number the next item would have by itself */
  next?: number
}

function htmlBlocks(items: Item[], ctx: HtmlCtx): string {
  const out: string[] = []
  // closing tags go on the line of the last item
  const lists: OpenList[] = []
  const closeTo = (n: number) => {
    while (lists.length > n) out[out.length - 1] += `</li></${lists.pop()!.tag}>`
  }
  // bookmarks of paragraphs with nothing to show go to what comes next
  let pending = ''
  const take = () => {
    const a = pending
    pending = ''
    return a
  }
  // empty lines wait for what comes after them: the last ones are not written (a cell must end in a paragraph, and has an
  // empty one after a table in it)
  let blanks = ''
  const lines = () => {
    if (blanks) out.push(blanks)
    blanks = ''
  }
  for (const i of items) {
    if (i.t !== 'p') {
      closeTo(0)
      lines()
      if (pending) out.push(take())
      if (i.t === 'code') {
        let code = i.paras.map((p) => codeText(p.runs)).join('\n')
        // (the line break before the end tag is not a line)
        if (code.endsWith('\n')) code += '\n'
        const at = i.paras.map((p) => anchors(p, ctx)).join('')
        out.push(`${at}<pre><code${i.lang ? ` class="language-${hEsc(i.lang)}"` : ''}>${hEsc(code)}</code></pre>`)
      } else out.push(`<table${ctx.as === 'clipboard' ? ' style="border-collapse:collapse"' : ''}>\n${i.rows.map((r) => `<tr>${r.map((c) => htmlCell(c, ctx)).join('')}</tr>`).join('\n')}\n</table>`)
      continue
    }
    const b = i.p
    const level = headingOf(b)
    const file = ctx.as === 'file'
    let list = listItem(b)
    // a saved file's list is a numbered or a bulleted one, and a numbered heading an item of it
    if (file && list) list = { bullet: !/^[\da-zA-Z]{1,4}[.)]$/.test(list.label), depth: list.depth, label: list.label, delim: list.delim }
    const inner = htmlInline(b.runs, !!level, ctx.images, file, ctx.as === 'clipboard').trim() + lastLine(b.runs)
    const at = anchors(b, ctx)
    if (list && (!level || file)) {
      // a marker HTML cannot number by: the item has it as text (on the clipboard it is still a numbered item)
      const literal = !file && !list.bullet && list.n === undefined
      const tag = list.bullet || (literal && ctx.as !== 'clipboard') ? 'ul' : 'ol'
      const key = tag + (literal ? ' none' : (list.type ?? ''))
      const depth = list.depth + 1
      // a shallower item, or another kind of list at this depth: the deeper / other list ends
      closeTo(lists[depth - 1]?.key === key ? depth : depth - 1)
      lines()
      let value = ''
      const open = (first: boolean) => {
        const type = !first || !list.type || list.type === '1' ? '' : ` type="${list.type}"`
        const start = !first || list.n === undefined || list.n === 1 ? '' : ` start="${list.n}"`
        lists.push({ tag, key, ...(first && list.n !== undefined ? { next: list.n } : {}) })
        out.push(`<${tag}${type}${start}${styleAttr(literal ? 'list-style-type:none' : '')}>`)
      }
      if (depth > lists.length) {
        // deeper: a list inside the open item
        while (lists.length < depth) open(lists.length === depth - 1)
      } else {
        out[out.length - 1] += '</li>'
        const next = lists[depth - 1].next
        if (list.n !== undefined && next !== undefined && next !== list.n) value = ` value="${list.n}"`
      }
      if (list.n !== undefined) lists[depth - 1].next = list.n + 1
      // (an item without text has its line, or it would be left out when read again as the first or the last: on the
      // clipboard that is right, it is where the selection ends)
      out.push(`<li${value}${dirOf(b, ctx)}>${take()}${at}${literal ? markerText(list.label, ctx) : ''}${inner || (literal || ctx.as === 'clipboard' ? '' : '<br>')}`)
      continue
    }
    closeTo(0)
    const label = level && list?.label ? markerText(list.label, ctx) : ''
    if (!inner && !label) {
      pending += at
      if (blankLine(b)) blanks += `${blanks && '\n'}<p><br></p>`
      continue
    }
    lines()
    const tag = level ? `h${level}` : 'p'
    out.push(`<${tag}${dirOf(b, ctx)}${styleAttr(alignCss(b, ctx))}>${take()}${at}${label}${inner}</${tag}>`)
  }
  closeTo(0)
  if (ctx.as === 'file') lines()
  if (pending) out.push(pending)
  return out.join('\n')
}

/** the elements of a page's body for the blocks (see docxToHtml), for what `as` says */
export function docxBodyHtml(blocks: Block[], images?: Pictures, as: HtmlForm = 'page'): string {
  return htmlBlocks(walk(blocks), { images, as, ids: new Set() })
}

/** The pictures of a document (paragraphs, table cells and text boxes) as data URLs, by part path; `part` reads a package part. */
export async function pictureData(blocks: Block[], part: (target: string) => Promise<Blob>): Promise<Pictures> {
  const targets = new Set<string>()
  const walk = (bs: Block[]) => {
    for (const b of bs) {
      if (b.t === 'p')
        for (const r of b.runs) {
          if (r.t === 'img') targets.add(r.target)
          if (r.t === 'box') walk(r.blocks)
        }
      if (b.t === 'tbl') for (const row of b.rows) for (const c of row.cells) walk(c.blocks)
    }
  }
  walk(blocks)
  const out: Pictures = new Map()
  for (const t of targets) {
    try {
      const blob = await part(t)
      const bytes = new Uint8Array(await blob.arrayBuffer())
      let s = ''
      for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
      out.set(t, `data:${blob.type || 'application/octet-stream'};base64,${btoa(s)}`)
    } catch {
      // a missing part: the picture is left out
    }
  }
  return out
}

// ---------------------------------------------------------------- PPTX

const bodyText = (t: TextBody | undefined) =>
  t
    ? t.paras
        .map((p) => (p.bullet ? p.bullet.text + ' ' : '') + p.runs.map((r) => (r.br ? '\n' : r.text)).join(''))
        .filter((l) => l.trim())
        .join('\n')
    : ''

/** the text of a slide's elements: shapes, tables, a diagram's shapes */
function elementsText(els: SlideEl[], out: string[]) {
  for (const el of els) {
    if (el.t === 'shape') {
      const t = bodyText(el.text)
      if (t) out.push(t, '')
    } else if (el.t === 'table') {
      for (const row of el.rows) out.push(row.cells.filter((c) => !c.hidden).map((c) => bodyText(c.text).replace(/\s+/g, ' ')).join('\t'))
      out.push('')
    } else if (el.t === 'diagram') elementsText(el.els, out)
  }
}

/** Text of each slide (shapes, tables, diagrams, speaker notes). */
export function slidesToText(slides: SlideModel[]): string {
  const out: string[] = []
  for (const s of slides) {
    out.push(`Slide ${s.number ?? s.index + 1}`, '')
    elementsText(s.els, out)
    if (s.notes?.trim()) out.push('Notes:', s.notes.trim(), '')
    out.push('')
  }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n'
}

// ---------------------------------------------------------------- CSV

/** RFC 4180 output (CRLF; fields with separators, quotes or line breaks are quoted). */
export { toCsv } from '../../core/convert'
