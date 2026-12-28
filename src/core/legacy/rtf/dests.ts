/** Destinations with content of their own: headers / footers, notes, bookmarks, fields, pictures, shapes. */
import { Part } from '../../ooxml'
import { escAttr } from '../../raw'
import { isSymbolFont } from '../../symbol'
import { charsetCp, decode } from './codepage'
import { HexSink } from './lexer'
import { type Field, type HfKind, type Item, type Shape, type State, Story } from './model'
import { drawingXml, pictImage, pictureGraphic, textBoxGraphic, type Anchor, type Image, type Pict } from './pictures'
import type { Chp } from './props'
import type { RtfReader } from './reader'
import { D_NONE, D_PICT, D_STORY, D_TEXT, runXml, TextAcc } from './text'

/** a bookmark name, as Word keeps them */
const markName = (s: string) => s.trim().slice(0, 40)

/** the link of a HYPERLINK field instruction */
function hyperlink(instr: string): string | undefined {
  const toks: string[] = []
  for (const m of instr.matchAll(/"((?:[^"\\]|\\.)*)"|(\S+)/g)) toks.push(m[1] !== undefined ? m[1].replace(/\\(.)/g, '$1') : m[2])
  let url: string | undefined
  let anchor: string | undefined
  for (let k = 1; k < toks.length; k++) {
    const t = toks[k]
    if (/^\\[a-z]$/i.test(t)) {
      const sw = t[1].toLowerCase()
      if (sw === 'l') anchor = toks[++k]
      else if (sw === 'o' || sw === 't' || sw === 'm') k++
    } else if (url === undefined) url = t
  }
  if (url) return 'r:' + url + (anchor ? '#' + anchor : '')
  return anchor ? 'a:' + anchor : undefined
}

/** a header or footer group */
export function headerFooter(r: RtfReader, kind: HfKind) {
  const st = r.st
  if (st.story !== r.body || st.dest !== D_STORY) {
    r.skip()
    return
  }
  r.flushRun()
  const tag = kind.startsWith('header') ? 'header' : 'footer'
  const part = new Part(`word/${tag}${++r.hfCount[tag]}.xml`)
  const story = new Story(part, 'hdr')
  st.story = story
  st.link = undefined
  st.onEnd = (s) => {
    r.sect.hf[kind] = { xml: r.finishStory(story, s), part }
  }
}

/** whether `text` begins with the note mark `mark` (and does not only go on: "2019" does not begin with the mark "2") */
function beginsWith(text: string | undefined, mark: string): boolean {
  if (!text?.startsWith(mark)) return false
  const after = text.slice(mark.length, mark.length + 2)
  return !((/\p{N}$/u.test(mark) && /^\p{N}/u.test(after)) || (/\p{L}$/u.test(mark) && /^\p{L}/u.test(after)))
}

/** the XML of an endnote whose relationships were made in the footnotes' part, with ones of the endnotes' part */
function toEndnotes(r: RtfReader, xml: string): string {
  const moved = new Map<string, string>()
  // (in tags only: text may say anything)
  return xml.replace(/<[^>]*>/g, (tag) =>
    tag.replace(/ r:(embed|id)="rId(\d+)"/g, (_, name: string, n: string) => {
      let id = moved.get(n)
      if (!id) {
        moved.set(n, (id = `rId${r.endPart.rels.length + 1}`))
        r.endPart.rels.push(r.notePart.rels[Number(n) - 1].replace(/Id="rId\d+"/, `Id="${id}"`))
      }
      return ` r:${name}="${id}"`
    }),
  )
}

export function footnote(r: RtfReader) {
  const st = r.st
  if (st.dest !== D_STORY || st.story.kind === 'note' || st.story.kind === 'hdr') {
    r.skip()
    return
  }
  r.flushRun()
  const before = st.story.items[st.story.items.length - 1]
  const mark = r.lastRun && r.lastRun.item === before && before.link === st.link && r.lastRun.sup && /^\S{1,10}$/.test(r.lastRun.text) ? r.lastRun : undefined
  const chftn = r.chftn
  r.chftn = undefined
  const rev = r.revOf(st.ch)
  const ref: Item = { xml: '', link: st.link }
  st.story.items.push(ref)
  const story = new Story(r.notePart, 'note')
  story.note = { end: false }
  const rPr = chftn?.rPr || '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
  st.story = story
  st.link = undefined
  st.onEnd = (s) => {
    const end = story.note!.end
    let blocks = r.finishStory(story, s)
    // \ftnalt may stand after a picture: what was related from the footnotes' part moves to the endnotes' one
    if (end) blocks = toEndnotes(r, blocks)
    const list = end ? r.endnotes : r.footnotes
    const id = list.length + 1
    const tag = end ? 'endnote' : 'footnote'
    list.push(`<w:${tag} w:id="${id}">${blocks}</w:${tag}>`)
    // without \chftn, a note has a mark of its own where the file says it: the superscript before it begins the note too
    const text = !chftn && !story.note!.auto && mark && beginsWith(story.note!.first, mark.text) ? mark.text : ''
    let run = `<w:r>${text ? mark!.rPr : rPr}<w:${tag}Reference${text ? ' w:customMarkFollows="1"' : ''} w:id="${id}"/></w:r>`
    if (text) {
      // (in a .docx the mark follows its reference, in one run)
      mark!.item.xml = ''
      run = run.replace('</w:r>', runXml(text, '').slice(5))
    }
    ref.xml = r.tracked(run, rev)
  }
}

/** \chftn: the note's mark (in a note), or the mark of the note that follows (in the text) */
export function noteMark(r: RtfReader) {
  const st = r.st
  if (st.dest !== D_STORY) return
  const note = st.story.note
  if (note) {
    note.auto = true
    r.item(`<w:r>${r.rPrOf(st)}<w:${note.end ? 'endnoteRef' : 'footnoteRef'}/></w:r>`)
  } else r.chftn = { rPr: r.rPrOf(st) }
}

export function bookmark(r: RtfReader, start: boolean, name: string) {
  const st = r.st
  const n = markName(name)
  if (!n || st.dest !== D_STORY) return
  if (start) {
    if (r.marks.has(n)) return
    const id = r.annId++
    r.marks.set(n, id)
    r.openMarks.add(id)
    r.item(`<w:bookmarkStart w:id="${id}" w:name="${escAttr(n)}"/>`)
  } else {
    const id = r.marks.get(n)
    if (id === undefined || !r.openMarks.has(id)) return
    r.openMarks.delete(id)
    r.item(`<w:bookmarkEnd w:id="${id}"/>`)
  }
}

export function fieldBegin(r: RtfReader) {
  const st = r.st
  const f: Field = { instr: new TextAcc(), outer: st.dest === D_TEXT ? st.acc : undefined, result: false, mark: -1, para: -1 }
  if (r.fields.length > 32) {
    r.skip()
    return
  }
  r.fields.push(f)
  st.onEnd = () => fieldEnd(r, f)
}

export function fieldResult(r: RtfReader) {
  const st = r.st
  const f = r.fields[r.fields.length - 1]
  if (!f) return
  f.result = true
  st.onEnd = (s) => {
    f.rch = s.ch
  }
  if (f.outer) {
    st.dest = D_TEXT
    st.acc = f.outer
    return
  }
  if (st.dest !== D_STORY) return
  const instr = f.instr.text()
  const name = /^\s*([A-Za-z]+)/.exec(instr)?.[1].toUpperCase()
  if (name === 'HYPERLINK') {
    const link = hyperlink(instr)
    if (link) {
      st.link = link
      r.dirty = true
    }
    f.kind = 'link'
  } else {
    r.flushRun()
    if (name === 'PAGE' || name === 'NUMPAGES' || name === 'SECTIONPAGES') f.kind = 'page'
    f.story = st.story
    f.mark = st.story.items.length
    f.para = st.story.paras
  }
}

function fieldEnd(r: RtfReader, f: Field) {
  const k = r.fields.lastIndexOf(f)
  if (k >= 0) r.fields.length = k
  const instr = f.instr.text().trim()
  const page = /^(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(instr)
  if (!page) {
    fieldValue(r, f, instr)
    return
  }
  if (f.outer) return
  const st = r.st
  r.flushRun()
  const attr = escAttr(` ${instr} `)
  const story = f.story
  if (f.kind === 'page' && story && story.paras === f.para && f.mark <= story.items.length) {
    const inner = story.items.splice(f.mark)
    const xml = inner.map((i) => i.xml).join('') || `<w:r>${r.rPrOf(st)}<w:t>1</w:t></w:r>`
    story.items.push({ xml: `<w:fldSimple w:instr="${attr}">${xml}</w:fldSimple>`, link: inner[0]?.link })
  } else if (!f.result) r.item(`<w:fldSimple w:instr="${attr}"><w:r>${r.rPrOf(st)}<w:t>1</w:t></w:r></w:fldSimple>`)
}

/** A field whose result the file leaves empty: what it shows is made from its instruction or its form field. */
function fieldValue(r: RtfReader, f: Field, instr: string) {
  const name = /^[A-Za-z]+/.exec(instr)?.[0].toUpperCase()
  const button = name === 'GOTOBUTTON' || name === 'MACROBUTTON'
  if (!button && name !== 'EQ' && name !== 'SYMBOL' && name !== 'FORMCHECKBOX' && name !== 'FORMDROPDOWN') return
  // (the button's text follows the name of its bookmark or macro; a field inside one gave its result to it)
  const target = button ? /^\S+\s+("[^"]*"|\S+)\s?([\s\S]*)$/.exec(instr) : null
  const label = target?.[2].replace(/\\\*\s*(MERGEFORMAT|CHARFORMAT)\s*$/i, '').trim()
  if (f.outer) {
    if (label) f.outer.str(label)
    return
  }
  const st = r.st
  if (st.dest !== D_STORY) return
  r.flushRun()
  if (f.result && !(f.story === st.story && f.para === st.story.paras && f.mark === st.story.items.length)) return
  const ch = (button || name === 'EQ' ? f.instr.ch : f.rch ?? f.instr.ch) ?? st.ch
  const rPr = (c: Chp) => r.rPrOf({ ...st, ch: c })
  if (button) {
    if (!label) return
    const to = name === 'GOTOBUTTON' ? markName(target![1].replace(/"/g, '')) : ''
    r.item(runXml(label, rPr(ch)), to && (to.startsWith('_') || r.marks.has(to)) ? 'a:' + to : st.link)
  } else if (name === 'EQ') {
    const xml = rubyXml(r, instr, ch, rPr)
    if (xml) r.item(xml)
  } else if (name === 'SYMBOL') {
    const xml = symbolXml(r, instr, ch, rPr)
    if (xml) r.item(xml)
  } else if (f.form) {
    const { res, def, items } = f.form
    // (25: the field has no value of its own yet)
    const value = res !== undefined && res !== 25 ? res : (def ?? 0)
    const text = name === 'FORMCHECKBOX' ? (value ? '\u2612' : '\u2610') : (items[value] ?? '')
    if (text) r.item(runXml(text, rPr(ch)))
  }
}

const RUBY_ALIGN = ['center', 'distributeLetter', 'distributeSpace', 'left', 'right']

/** `EQ \* jcN \* "Font:…" \* hpsN \o\ad(\s\up n(reading),base)`: Word's phonetic guide (furigana, pinyin) as `w:ruby` */
function rubyXml(r: RtfReader, instr: string, ch: Chp, rPr: (c: Chp) => string): string | undefined {
  const m = /\\o(?:\\a[cdlr])?\s*\(\s*\\s\s*\\up\s*(\d+(?:\.\d+)?)\s*\(/i.exec(instr)
  if (!m) return
  let k = m.index + m[0].length
  // the text up to the parenthesis that closes it; a backslash takes the next character as it is
  const part = () => {
    let out = ''
    for (let depth = 0; k < instr.length; k++) {
      let c = instr[k]
      if (c === '\\' && k + 1 < instr.length) c = instr[++k]
      else if (c === '(') depth++
      else if (c === ')' && !depth--) {
        k++
        return out
      }
      out += c
    }
  }
  const reading = part()
  const comma = /\s*[,;]/y
  comma.lastIndex = k
  if (reading === undefined || !comma.test(instr)) return
  k = comma.lastIndex
  const base = part()
  if (!base) return
  const size = ch.fs ?? r.styles.defChp.fs ?? 24
  const hps = Number(/\\\*\s*hps(\d+)/i.exec(instr)?.[1]) || Math.round(size / 2)
  const font = /\\\*\s*"Font:([^"]*)"/i.exec(instr)?.[1]
  const f = font === undefined ? undefined : r.fontNamed(font)
  const align = RUBY_ALIGN[Number(/\\\*\s*jc(\d)/i.exec(instr)?.[1] ?? 2)] ?? 'distributeSpace'
  const cp = charsetCp(r.tables.fonts.get(f ?? ch.f ?? -1)?.charset, r.ansi)
  const lid = cp === 936 ? 'zh-CN' : cp === 950 ? 'zh-TW' : cp === 949 ? 'ko-KR' : 'ja-JP'
  return (
    `<w:r>${rPr(ch)}<w:ruby><w:rubyPr><w:rubyAlign w:val="${align}"/><w:hps w:val="${hps}"/>` +
    `<w:hpsRaise w:val="${Math.round(Number(m[1]) * 2)}"/><w:hpsBaseText w:val="${size}"/><w:lid w:val="${lid}"/></w:rubyPr>` +
    `<w:rt>${runXml(reading, rPr({ ...ch, fs: hps, ...(f === undefined ? {} : { f }) }))}</w:rt>` +
    `<w:rubyBase>${runXml(base, rPr(ch))}</w:rubyBase></w:ruby></w:r>`
  )
}

/** `SYMBOL code \f "font" \s size`: the character of Insert Symbol (`\u`: a Unicode code, else one of the code page) */
function symbolXml(r: RtfReader, instr: string, ch: Chp, rPr: (c: Chp) => string): string | undefined {
  let code = Number(/^SYMBOL\s+(0x[0-9a-f]+|\d+)/i.exec(instr)?.[1])
  if (!(code >= 0x20 && code <= 0xffff)) return
  const font = /\\f\s+(?:"([^"]*)"|([^\s\\]+))/i.exec(instr)
  const name = font?.[1] ?? font?.[2] ?? r.tables.fonts.get(ch.f ?? r.styles.defChp.f ?? -1)?.name
  if (!name) return
  if (isSymbolFont(name)) {
    if (code < 0x100) code += 0xf000
  } else if (code >= 0x80 && code < 0x100 && !/\\u/i.test(instr)) code = decode(Uint8Array.of(code), r.ansi).charCodeAt(0)
  const pt = Number(/\\s\s+(\d+)/i.exec(instr)?.[1])
  const char = code.toString(16).toUpperCase().padStart(4, '0')
  return `<w:r>${rPr(pt > 0 && pt <= 1638 ? { ...ch, fs: pt * 2 } : ch)}<w:sym w:font="${escAttr(name)}" w:char="${char}"/></w:r>`
}

/** the date and time of `\revtim`, else `\printim`, else `\creatim`, in the text of the `\info` group */
export function infoDate(info: string): { day: string; time: string } | undefined {
  for (const name of ['revtim', 'printim', 'creatim']) {
    const words = new RegExp(`\\\\${name}((?:\\s*\\\\[a-z]+\\d*)*)`).exec(info)?.[1]
    if (!words) continue
    const n = (w: string) => Number(new RegExp(`\\\\${w}(\\d+)`).exec(words)?.[1] ?? NaN)
    const [y, mo, dy, h, min] = [n('yr'), n('mo'), n('dy'), n('hr') || 0, n('min') || 0]
    if (!(y > 0 && mo >= 1 && mo <= 12 && dy >= 1 && dy <= 31 && h < 24 && min < 60)) continue
    const two = (v: number) => String(v).padStart(2, '0')
    return { day: `${y}-${two(mo)}-${two(dy)}`, time: `${two(h)}:${two(min)}` }
  }
}

/**
 * `\chdate`, `\chtime`: a DATE / TIME field. Its result is the date the file gives, never the clock's, so that every
 * conversion of a file is the same; without one the field has no result.
 */
export function dateTime(r: RtfReader, kind: 'DATE' | 'TIME') {
  if (r.st.dest !== D_STORY) return
  const [format, text] = kind === 'DATE' ? ['yyyy-MM-dd', r.date?.day] : ['HH:mm', r.date?.time]
  const instr = `w:instr="${escAttr(` ${kind} \\@ "${format}" `)}"`
  r.item(text ? `<w:fldSimple ${instr}>${runXml(text, r.rPrOf(r.st))}</w:fldSimple>` : `<w:fldSimple ${instr}/>`)
}

export function pictBegin(r: RtfReader) {
  const st = r.st
  const p: Pict = { data: new HexSink() }
  r.pict = p
  st.dest = D_PICT
  st.onEnd = (s) => pictEnd(r, p, s)
}

function pictEnd(r: RtfReader, p: Pict, s: State) {
  if (r.pict === p) r.pict = undefined
  const img = p.kind === 'mac' || p.kind === 'other' ? undefined : pictImage(p)
  if (s.pictTo) {
    if (img) s.pictTo.img = img
    return
  }
  const metafile = img?.ext === 'wmf' || img?.ext === 'emf'
  if (s.shppict) {
    r.shppict = img && !metafile ? 'ok' : 'fail'
    // a metafile waits for \nonshppict, whose bitmap would be shown in its place
    if (metafile) r.held = img
    else if (img) emitPicture(r, img)
    return
  }
  // (the metafile that waits stands unless this is a bitmap: see `nonShapePictEnd`)
  if (!img || (r.held && metafile)) return
  r.held = undefined
  emitPicture(r, img)
}

function emitPicture(r: RtfReader, img: Image) {
  const st = r.st
  if (st.dest !== D_STORY) return
  const name = r.media.name(img)
  const rid = st.story.part.rel('image', 'media/' + name)
  const id = r.media.id()
  r.item(`<w:r>${drawingXml(id, img.w, img.h, pictureGraphic(id, rid, img), 'Picture')}</w:r>`)
}

/** shows the metafile of `\shppict` that nothing better has replaced */
export function emitHeld(r: RtfReader) {
  const img = r.held
  r.held = undefined
  if (img) emitPicture(r, img)
}

export function shapeBegin(r: RtfReader, group: boolean) {
  const st = r.st
  r.flushRun()
  const parent = r.shapes[r.shapes.length - 1]
  const story = st.dest === D_STORY ? st.story : parent?.story
  const sh: Shape = { l: 0, t: 0, r: 0, b: 0, behind: false, z: 0, props: new Map(), group, story }
  r.shapes.push(sh)
  st.dest = D_NONE
  st.onEnd = () => shapeEnd(r, sh)
}

function shapeEnd(r: RtfReader, sh: Shape) {
  const k = r.shapes.lastIndexOf(sh)
  if (k >= 0) r.shapes.length = k
  const parent = r.shapes[r.shapes.length - 1]
  const story = sh.story
  if ((!sh.img && sh.txt === undefined) || !story) return
  if (parent) parent.shown = true
  const pr = sh.props
  const w = sh.r - sh.l > 0 ? sh.r - sh.l : (sh.img?.w ?? 1440)
  const h = sh.b - sh.t > 0 ? sh.b - sh.t : (sh.img?.h ?? 720)
  let anchor: Anchor | undefined
  if (!parent && pr.get('fPseudoInline') !== '1') {
    const relH = sh.relH ?? ['margin', 'page', 'column', 'character'][Number(pr.get('posrelh') ?? 2)] ?? 'column'
    const relV = sh.relV ?? ['margin', 'page', 'paragraph', 'line'][Number(pr.get('posrelv') ?? 2)] ?? 'paragraph'
    anchor = { x: sh.l, y: sh.t, relH, relV, wrap: sh.wr ?? 2, wrapSide: sh.wrk, behind: sh.behind || pr.get('fBehindDocument') === '1', z: sh.z }
  }
  const id = r.media.id()
  let graphic: string
  if (sh.img) {
    const rid = story.part.rel('image', 'media/' + r.media.name(sh.img))
    graphic = pictureGraphic(id, rid, sh.img, w, h)
  } else {
    const color = (v: string | undefined, d: string | undefined) => {
      const n = v === undefined ? NaN : Number(v)
      if (!Number.isFinite(n) || n < 0 || n > 0xffffff) return d
      return [n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff].map((c) => c.toString(16).padStart(2, '0')).join('').toUpperCase()
    }
    const fill = pr.get('fFilled') === '0' ? undefined : color(pr.get('fillColor'), 'FFFFFF')
    const line = pr.get('fLine') === '0' ? undefined : color(pr.get('lineColor'), '000000')
    const n = (key: string, d: number) => {
      const v = Number(pr.get(key))
      return Number.isFinite(v) && v >= 0 ? v : d
    }
    graphic = textBoxGraphic(w, h, sh.txt ?? '', fill, line, n('lineWidth', 9525), [n('dxTextLeft', 91440), n('dyTextTop', 45720), n('dxTextRight', 91440), n('dyTextBottom', 45720)])
  }
  const drawing = drawingXml(id, w, h, graphic, sh.img ? 'Picture' : 'Text Box', anchor)
  if (r.st.dest === D_STORY && r.st.story === story) r.item(`<w:r>${drawing}</w:r>`)
  else {
    r.flushRun()
    story.items.push({ xml: `<w:r>${drawing}</w:r>` })
  }
}

/** \shptxt: the text of a text box */
export function shapeText(r: RtfReader) {
  const st = r.st
  const sh = r.shapes[r.shapes.length - 1]
  if (!sh) {
    r.skip()
    return
  }
  const story = new Story(st.story.part, 'box')
  st.story = story
  st.dest = D_STORY
  st.link = undefined
  st.onEnd = (s) => {
    sh.txt = r.finishStory(story, s)
  }
}

/** \shprslt: what a reader without shapes shows, skipped when the shape is shown */
export function shapeResult(r: RtfReader) {
  const sh = r.shapes[r.shapes.length - 1]
  if (sh && (sh.img || sh.txt !== undefined || sh.shown)) r.skip()
  else r.st.dest = D_STORY
}
