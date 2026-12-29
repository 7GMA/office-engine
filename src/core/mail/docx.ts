/**
 * A mail message as a document: its subject, a table of who sent it to whom and when, its attachments, then its
 * body (HTML with its tables and the pictures it carries, plain text, or Outlook's RTF), then the messages attached
 * to it. Pictures the HTML loads from the web are never fetched.
 */
import { parasToDocx, parasXml, type ImportCell, type ImportPara, type ImportRun } from '../convert'
import { htmlToParas } from '../html'
import { dataPicture, importParas, type PictureBytes, readPicture, sizedPicture } from '../htmlimport'
import { rtfToDocx } from '../legacy/rtf'
import { sameBytes } from '../opc'
import { crc32 } from '../zipwrite'
import type { MailAddress, MailAttachment, MailBody, MailMessage, MailTexts } from './types'

const GREY = '#595959'
const LABEL_SHARE = 0.16

/** what a message's document is built with */
interface Ctx {
  texts: MailTexts
  locale?: string
  /** attachments a body shows (its pictures): not listed */
  shown: Set<MailAttachment>
  /** the attachments looked at as pictures, and the pictures met by length and CRC-32 (see `sharedBytes`) */
  attached: Map<MailAttachment, PictureBytes | null>
  met: Map<string, Uint8Array>
  /** false: the document cannot hold pictures (the parts around an RTF body): cid: ones are not drawn, and stay listed */
  pictures?: false
}

/** the label of an Outlook item that is not a plain message */
function itemLabel(itemClass: string | undefined, t: MailTexts): string | undefined {
  if (!itemClass) return undefined
  const c = itemClass.toLowerCase()
  const i = t.item
  if (c.startsWith('ipm.schedule.meeting.request')) return i.meetingRequest
  if (c.startsWith('ipm.schedule.meeting.canceled')) return i.meetingCanceled
  if (c.startsWith('ipm.schedule.meeting.resp.pos')) return i.meetingAccepted
  if (c.startsWith('ipm.schedule.meeting.resp.neg')) return i.meetingDeclined
  if (c.startsWith('ipm.schedule.meeting.resp.tent')) return i.meetingTentative
  if (c.startsWith('ipm.appointment')) return i.appointment
  if (c.startsWith('ipm.contact')) return i.contact
  if (c.startsWith('ipm.task')) return i.task
  if (c.startsWith('ipm.stickynote')) return i.note
  if (c.startsWith('report.')) return i.report
  return undefined
}

function formatDate(d: Date, locale: string | undefined): string {
  try {
    return new Intl.DateTimeFormat(locale, { dateStyle: 'full', timeStyle: 'short' }).format(d)
  } catch {
    return d.toUTCString()
  }
}

export function formatSize(n: number, locale?: string): string {
  const f = (v: number, digits: number) => new Intl.NumberFormat(locale, { maximumFractionDigits: digits }).format(v)
  if (n < 1024) return `${f(n, 0)} B`
  if (n < 1024 * 1024) return `${f(n / 1024, 0)} KB`
  return `${f(n / 1024 / 1024, 1)} MB`
}

/** an address as runs: the name, and the address in angle brackets (a mailto: link) */
function addressRuns(list: MailAddress[]): ImportRun[] {
  const runs: ImportRun[] = []
  list.forEach((a, k) => {
    if (k) runs.push({ text: '; ' })
    if (a.name) runs.push({ text: a.name })
    if (a.addr) {
      const href = /^[^\s@<>"]+@[^\s@<>"]+$/.test(a.addr) ? `mailto:${a.addr}` : undefined
      if (a.name) runs.push({ text: ' <', set: { color: GREY } })
      runs.push({ text: a.addr, set: a.name ? { color: GREY } : undefined, ...(href ? { href } : {}) })
      if (a.name) runs.push({ text: '>', set: { color: GREY } })
    }
  })
  return runs
}

const tight = (runs: ImportRun[]): ImportPara => ({ runs, after: 2 })

/** a row of the header table: its label and value */
function row(label: string, value: ImportPara[]): ImportCell[] {
  return [{ paras: [tight([{ text: label, set: { color: GREY } }])] }, { paras: value }]
}

// ---------------------------------------------------------------- bodies

/** the `src` of a picture loaded from the web */
const REMOTE_SRC = /\bsrc\s*=\s*(?:["']\s*)?(?:https?:)?\/\//gi

/**
 * How many pictures an HTML text loads from the web: `<img … src=…>`, the `src` matched inside its tag. As one pattern
 * (`<img\b[^>]*?\bsrc…`) the end of the tag was looked for from every `<img`, to the end of a text without a ">".
 */
function remotePictures(html: string): number {
  const img = /<img\b/gi
  let n = 0
  let gt = -1
  let head = ''
  while (img.exec(html)) {
    const from = img.lastIndex
    if (gt < from) {
      gt = html.indexOf('>', from)
      if (gt < 0) gt = html.length
      head = html.slice(0, gt)
    }
    REMOTE_SRC.lastIndex = from
    // (none before the tag's end: none for a later `<img` before it either)
    const found = REMOTE_SRC.test(head)
    img.lastIndex = found ? REMOTE_SRC.lastIndex : gt
    if (found) n++
  }
  return n
}

/** the bytes of a picture, or the equal ones met before: a logo each reply of a thread brings along is in the document once */
function sharedBytes(data: Uint8Array, { met }: Ctx): Uint8Array {
  const key = `${data.length} ${crc32(data)}`
  const first = met.get(key)
  if (!first) met.set(key, data)
  return first && sameBytes(first, data) ? first : data
}

/** an attachment as a picture (null: it is none), looked at once however often it is shown */
function pictureIn(a: MailAttachment, ctx: Ctx): PictureBytes | null {
  let p = ctx.attached.get(a)
  if (p === undefined) {
    p = a.data ? readPicture(a.data) : null
    if (p) p.data = sharedBytes(p.data, ctx)
    ctx.attached.set(a, p)
  }
  return p
}

/** an HTML body, with the pictures the message carries; how many pictures it loads from the web */
function htmlBody(html: string, attachments: MailAttachment[], ctx: Ctx): { paras: ImportPara[]; remote: number } {
  // what the HTML can name an attachment by (its Content-ID, location or name): the first that has it
  const named = new Map<string, MailAttachment>()
  for (const a of attachments) {
    if (a.data) for (const n of [a.cid, a.location, a.name]) if (n && !named.has(n.toLowerCase())) named.set(n.toLowerCase(), a)
  }
  const find = (src: string): MailAttachment | undefined => {
    if (ctx.pictures === false || /^(?:data:|https?:|\/\/)/i.test(src)) return undefined
    try {
      return named.get(decodeURIComponent(src.replace(/^cid:/i, '')).trim().toLowerCase())
    } catch {
      return undefined
    }
  }
  const picture: typeof dataPicture = (src, w, h, alt) => {
    const a = find(src)
    if (!a) {
      const p = dataPicture(src, w, h, alt)
      return p && { ...p, data: sharedBytes(p.data, ctx) }
    }
    const bytes = pictureIn(a, ctx)
    const p = bytes && sizedPicture(bytes, w, h, alt)
    // a picture the body shows is not listed with the attachments; one it names and cannot draw (no size to be read) stays listed
    if (p) ctx.shown.add(a)
    return p
  }
  const known = (src: string) => {
    const a = find(src)
    return !!a && !!pictureIn(a, ctx)
  }
  // (a picture is named by the HTML's own address until its bytes are taken: as a data: URL each use was a copy of it)
  const paras = importParas(htmlToParas(html, false, { tables: true, layout: true, picture: known }), { levels: true, picture })
  return { paras, remote: remotePictures(html) }
}

const URL_RE = /\bhttps?:\/\/[^\s<>"]+[^\s<>".,;:!?)\]'}]/g

/** a plain-text body: a paragraph per line, web addresses as links, quoted lines (">") grey */
function textBody(text: string): ImportPara[] {
  return text
    .replace(/^﻿/, '')
    // (not `\s+$`: a browser reads a run of spaces inside the text again from each of them)
    .trimEnd()
    .split(/\r\n|\r|\n/)
    .map((line): ImportPara => {
      const set = /^\s*>/.test(line) ? { color: GREY } : undefined
      const runs: ImportRun[] = []
      let at = 0
      for (const m of line.matchAll(URL_RE)) {
        if (m.index! > at) runs.push({ text: line.slice(at, m.index), set })
        runs.push({ text: m[0], href: m[0], set: { ...set, color: '#0563c1', u: 'single' } })
        at = m.index! + m[0].length
      }
      if (at < line.length) runs.push({ text: line.slice(at), set })
      return { runs, after: 0 }
    })
}

function bodyParas(body: MailBody[], attachments: MailAttachment[], ctx: Ctx): { paras: ImportPara[]; remote: number } {
  const paras: ImportPara[] = []
  let remote = 0
  for (const b of body) {
    if ('html' in b) {
      const h = htmlBody(b.html, attachments, ctx)
      paras.push(...h.paras)
      remote += h.remote
    } else if ('rtf' in b) {
      // (an RTF body other than the document's own: its plain text)
      if (b.text) paras.push(...textBody(b.text))
    } else paras.push(...textBody(b.text))
  }
  return { paras, remote }
}

// ---------------------------------------------------------------- the document

/** the subject, the item's kind, the header table and notices; `depth` > 0: an attached message */
function headParas(msg: MailMessage, ctx: Ctx, depth: number, remote: number): ImportPara[] {
  const t = ctx.texts
  const out: ImportPara[] = []
  if (depth) out.push({ runs: [{ text: t.attached, set: { color: GREY, sz: 9 } }], after: 0 })
  out.push({ runs: [{ text: msg.subject || t.noSubject, set: { b: true, sz: depth ? 13 : 16 } }], heading: depth ? 2 : 1, after: 6 })
  const notes = [itemLabel(msg.itemClass, t), msg.importance === 'high' ? t.highImportance : msg.importance === 'low' ? t.lowImportance : undefined].filter(Boolean) as string[]
  if (notes.length) out.push({ runs: [{ text: notes.join(' · '), set: { color: msg.importance === 'high' ? '#c00000' : GREY } }], after: 6 })
  const rows: ImportCell[][] = []
  if (msg.from.length) rows.push(row(t.from, [tight(addressRuns(msg.from))]))
  if (msg.date || msg.dateText) rows.push(row(t.sent, [tight([{ text: msg.date ? formatDate(msg.date, ctx.locale) : msg.dateText! }])]))
  if (msg.to.length) rows.push(row(t.to, [tight(addressRuns(msg.to))]))
  if (msg.cc.length) rows.push(row(t.cc, [tight(addressRuns(msg.cc))]))
  if (msg.bcc.length) rows.push(row(t.bcc, [tight(addressRuns(msg.bcc))]))
  const listed = msg.attachments.filter((a) => !a.hidden && !ctx.shown.has(a))
  if (listed.length) {
    rows.push(row(t.attachments, listed.map((a) => tight([{ text: a.name }, ...(a.data ? [{ text: `  ${formatSize(a.data.length, ctx.locale)}`, set: { color: GREY } }] : [])]))))
  }
  if (rows.length) out.push({ runs: [], table: { rows, widths: [LABEL_SHARE, 1 - LABEL_SHARE] } })
  if (msg.encrypted) out.push({ runs: [{ text: t.encrypted, set: { i: true, color: GREY } }], after: 4 })
  if (remote) out.push({ runs: [{ text: t.remotePictures, set: { i: true, color: GREY, sz: 9 } }], after: 4 })
  out.push({ runs: [], rule: true, after: 12 })
  return out
}

/** a message and those attached to it, in order */
function messageParas(msg: MailMessage, ctx: Ctx, depth: number): ImportPara[] {
  // the body first: the pictures it shows are not listed as attachments
  const body = bodyParas(msg.body, msg.attachments, ctx)
  const out = [...headParas(msg, ctx, depth, body.remote), ...body.paras]
  for (const a of msg.attachments) if (a.message) out.push({ runs: [], after: 12 }, ...messageParas(a.message, ctx, depth + 1))
  return out
}

/** the attachments that can be saved: those listed in the document, with their bytes */
export function savedAttachments(msg: MailMessage, shown: Set<MailAttachment>): MailAttachment[] {
  return msg.attachments.filter((a) => a.data && !a.hidden && !shown.has(a))
}

/** Builds the document a message is shown as; also the attachments listed in it that can be saved. */
export async function mailToDocx(msg: MailMessage, texts: MailTexts, locale?: string): Promise<{ docx: Blob; attachments: MailAttachment[] }> {
  const ctx: Ctx = { texts, locale, shown: new Set(), attached: new Map(), met: new Map() }
  const only = msg.body.length === 1 ? msg.body[0] : null
  if (only && 'rtf' in only) {
    // Outlook rich text: the RTF converted, the header and the attached messages around it (direct formatting only)
    const around: Ctx = { ...ctx, pictures: false }
    const rest = msg.attachments.flatMap((a) => (a.message ? [{ runs: [], after: 12 } as ImportPara, ...messageParas(a.message, around, 1)] : []))
    const before = parasXml(headParas(msg, ctx, 0, 0))
    try {
      const docx = await rtfToDocx(only.rtf, { before, after: parasXml(rest) })
      return { docx, attachments: savedAttachments(msg, ctx.shown) }
    } catch {
      // damaged RTF: the plain text
      msg = { ...msg, body: only.text ? [{ text: only.text }] : [] }
      ctx.shown.clear()
    }
  }
  const docx = await parasToDocx(messageParas(msg, ctx, 0))
  return { docx, attachments: savedAttachments(msg, ctx.shown) }
}
