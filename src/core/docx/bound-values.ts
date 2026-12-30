/**
 * A content control of a list, a date or a check box shows its value in another form than the file keeps it in. Here is
 * each form of each: the text a value is shown as, and the value a text stands for (`bound.ts`).
 */
import { getAttr, kidOf, kidsOf, local, setAttr, el, prefixOf, type RNode } from '../raw'

export type Kind = 'text' | 'list' | 'date' | 'checkbox' | 'picture'

const KINDS: Record<string, Kind> = { text: 'text', dropDownList: 'list', comboBox: 'list', date: 'date', checkbox: 'checkbox', picture: 'picture' }

/** what `w:sdtPr` names a control as, of the kinds that are followed */
export function kindOf(pr: RNode | undefined): { kind: Kind; node: RNode } | undefined {
  for (const node of kidsOf(pr)) {
    const kind = KINDS[local(node.q)]
    if (kind) return { kind, node }
  }
  return undefined
}

const val = (n: RNode | undefined, name = 'val') => (n ? getAttr(n, name, true) : undefined)

export interface Form {
  /** the text the control shows for `value`; undefined: none is known, the control keeps its text */
  shown(value: string): string | undefined
  /** the value `text` stands for, where the place holds `current`; undefined: it cannot be told */
  stored(text: string, current: string): string | undefined
  /** notes `value` in the control's properties, beside its text; whether that changed them */
  mark(value: string): boolean
}

const set = (n: RNode, name: string, value: string) => {
  if (val(n, name) === value) return false
  setAttr(n, `${prefixOf(n.q)}${name}`, value)
  return true
}

function list(node: RNode): Form {
  const combo = local(node.q) === 'comboBox'
  const items = kidsOf(node, 'listItem').map((i) => ({ value: val(i, 'value') ?? '', shown: val(i, 'displayText') ?? val(i, 'value') ?? '' }))
  return {
    shown: (value) => items.find((i) => i.value === value)?.shown ?? (combo ? value : undefined),
    stored: (text, current) => (items.find((i) => i.value === current && i.shown === text) ?? items.find((i) => i.shown === text))?.value ?? (combo || !text ? text : undefined),
    // (Word keeps the last value chosen beside the list)
    mark: (value) => val(node, 'lastValue') !== undefined && set(node, 'lastValue', value),
  }
}

interface Names {
  long: string[]
  short: string[]
}
const known = new Map<string, { months: Names[]; days: Names } | undefined>()

/** the names of months (alone, and beside a day) and of weekdays in a language; undefined: the language is not one */
function names(lang: string) {
  if (known.has(lang)) return known.get(lang)
  let out: { months: Names[]; days: Names } | undefined
  try {
    const locale = new Intl.Locale(lang, { calendar: 'gregory', numberingSystem: 'latn' })
    const part = (options: Intl.DateTimeFormatOptions, type: string, dates: Date[]) => {
      const format = new Intl.DateTimeFormat(locale, { ...options, timeZone: 'UTC' })
      return dates.map((d) => format.formatToParts(d).find((p) => p.type === type)?.value ?? '')
    }
    const months = Array.from({ length: 12 }, (_, m) => new Date(Date.UTC(2023, m, 15)))
    const week = Array.from({ length: 7 }, (_, d) => new Date(Date.UTC(2023, 0, 1 + d)))
    out = {
      months: [false, true].map((day) => ({
        long: part({ month: 'long', ...(day ? { day: 'numeric' } : {}) }, 'month', months),
        short: part({ month: 'short', ...(day ? { day: 'numeric' } : {}) }, 'month', months),
      })),
      days: { long: part({ weekday: 'long' }, 'weekday', week), short: part({ weekday: 'short' }, 'weekday', week) },
    }
  } catch {
    out = undefined
  }
  if (known.size > 100) known.clear()
  known.set(lang, out)
  return out
}

/** a picture of a date as its parts: runs of d, M and y, and the text between */
function picture(format: string): (string | { d: 'd' | 'M' | 'y'; n: number })[] | undefined {
  if (format.length > 80) return undefined
  const out: (string | { d: 'd' | 'M' | 'y'; n: number })[] = []
  for (const m of format.matchAll(/'([^']*)'?|(d+|M+|y+)|([hHms]+)|(.)/gs)) {
    // (a time in a date is not one value of a day)
    if (m[3]) return undefined
    if (m[2]) out.push({ d: m[2][0] as 'd' | 'M' | 'y', n: m[2].length })
    else out.push(m[1] ?? m[4])
  }
  // (more parts than a date has would only make reading one slow)
  return out.filter((t) => typeof t !== 'string').length <= 6 ? out : undefined
}

type Day = [number, number, number]
const real = ([y, m, d]: Day): Day | undefined => {
  const at = new Date(Date.UTC(2000, m - 1, d))
  at.setUTCFullYear(y, m - 1, d)
  return y > 0 && at.getUTCMonth() === m - 1 && at.getUTCDate() === d ? [y, m, d] : undefined
}
const two = (n: number) => String(n).padStart(2, '0')
const iso = ([y, m, d]: Day) => `${String(y).padStart(4, '0')}-${two(m)}-${two(d)}`
const ISO = /^\s*(\d{4})-(\d\d)-(\d\d)(?=$|T)/
const fromIso = (text: string): Day | undefined => {
  const m = ISO.exec(text)
  return m ? real([Number(m[1]), Number(m[2]), Number(m[3])]) : undefined
}
const fold = (s: string) => s.normalize('NFC').toLowerCase().replace(/\.$/, '')
const escaped = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

function formatDay(day: Day, format: string, lang: string): string | undefined {
  const parts = picture(format)
  const said = names(lang)
  if (!parts || !said) return undefined
  const [y, m, d] = day
  const weekday = new Date(`${iso(day)}T00:00:00Z`).getUTCDay()
  const beside = parts.some((p) => typeof p !== 'string' && p.d === 'd' && p.n < 3) ? 1 : 0
  return parts
    .map((p) => {
      if (typeof p === 'string') return p
      if (p.d === 'y') return p.n <= 2 ? two(y % 100) : String(y)
      if (p.d === 'M') return p.n >= 4 ? said.months[beside].long[m - 1] : p.n === 3 ? said.months[beside].short[m - 1] : p.n === 2 ? two(m) : String(m)
      return p.n >= 4 ? said.days.long[weekday] : p.n === 3 ? said.days.short[weekday] : p.n === 2 ? two(d) : String(d)
    })
    .join('')
}

/** the day `text` says, by the picture and language of the control (a day written 2026-05-04 is one in any) */
function readDay(text: string, format: string | undefined, lang: string): Day | undefined {
  const plain = text.trim()
  if (/^\d{4}-\d\d-\d\d$/.test(plain)) return fromIso(plain)
  const parts = format === undefined ? undefined : picture(format)
  const said = names(lang)
  if (!parts || !said || plain.length > 100) return undefined
  const all = (kind: 'months' | 'days', size: 'long' | 'short') => (kind === 'days' ? [said.days[size]] : said.months.map((x) => x[size]))
  const read: { d: 'd' | 'M' | 'y'; lists?: string[][] }[] = []
  let source = ''
  for (const p of parts) {
    if (typeof p === 'string') source += /\s/.test(p) ? '\\s*' : p === '.' || p === ',' ? `${escaped(p)}?` : escaped(p)
    else if (p.n >= 3 && p.d !== 'y') {
      const lists = all(p.d === 'M' ? 'months' : 'days', p.n === 3 ? 'short' : 'long')
      const either = [...new Set(lists.flat().map(fold))].sort((a, b) => b.length - a.length)
      source += `(${either.map(escaped).join('|')})\\.?`
      read.push({ d: p.d, lists })
    } else {
      source += p.d === 'y' ? (p.n <= 2 ? '(\\d{2}|\\d{4})' : '(\\d{4})') : '(\\d{1,2})'
      read.push({ d: p.d })
    }
  }
  const found = new RegExp(`^${source}$`, 'iu').exec(plain.normalize('NFC'))
  if (!found) return undefined
  let y: number | undefined
  let m: number | undefined
  let d: number | undefined
  for (const [i, part] of read.entries()) {
    const s = found[i + 1]
    if (part.d === 'M') m = part.lists ? part.lists.map((l) => l.findIndex((n) => fold(n) === fold(s))).find((k) => k >= 0)! + 1 : Number(s)
    // (a day's name beside its number says nothing more)
    else if (part.d === 'd') d = part.lists ? d : Number(s)
    // (two digits of a year: 1930 to 2029, as Word takes them)
    else y = s.length === 2 ? Number(s) + (Number(s) < 30 ? 2000 : 1900) : Number(s)
  }
  return y === undefined || m === undefined || d === undefined ? undefined : real([y, m, d])
}

function date(node: RNode): Form {
  const format = val(kidOf(node, 'dateFormat'))
  const lang = val(kidOf(node, 'lid')) || 'en-US'
  const calendar = val(kidOf(node, 'calendar'))
  const mapped = val(kidOf(node, 'storeMappedDataAs'))
  // (other calendars are not counted here)
  const gregorian = !calendar || calendar === 'gregorian'
  const day = (text: string) => (gregorian ? readDay(text, format, lang) : undefined)
  const form = (d: Day, current: string) => (mapped === 'date' || (!mapped && /^\d{4}-\d\d-\d\d$/.test(current)) ? iso(d) : `${iso(d)}T00:00:00Z`)
  return {
    shown: (value) => {
      if (mapped === 'text') return value
      const d = fromIso(value)
      return d && gregorian && format !== undefined ? formatDay(d, format, lang) : undefined
    },
    stored: (text, current) => {
      if (mapped === 'text' || !text) return text
      const d = day(text)
      if (!d) return undefined
      const had = fromIso(current)
      return had && iso(had) === iso(d) ? current : form(d, current)
    },
    mark: (value) => {
      const d = mapped === 'text' ? day(value) : fromIso(value)
      if (d) return set(node, 'fullDate', `${iso(d)}T00:00:00Z`)
      const had = node.a
      // (no day: none is said of the one before)
      node.a = node.a.replace(/\s+(?:[\w.-]+:)?fullDate\s*=\s*(?:"[^"]*"|'[^']*')/, '')
      return node.a !== had
    },
  }
}

function checkbox(node: RNode): Form {
  const glyph = (state: string, def: number) => {
    const code = parseInt(val(kidOf(node, state)) ?? '', 16)
    return String.fromCodePoint(code > 0 && code <= 0x10ffff ? code : def)
  }
  const on = glyph('checkedState', 0x2612)
  const off = glyph('uncheckedState', 0x2610)
  const is = (value: string) => (/^\s*(true|1|on)\s*$/i.test(value) ? true : /^\s*(false|0|off)\s*$/i.test(value) ? false : undefined)
  return {
    shown: (value) => (is(value) === undefined ? undefined : is(value) ? on : off),
    stored: (text, current) => {
      const now = text === on ? true : text === off ? false : undefined
      if (now === undefined) return undefined
      if (is(current) === now) return current
      return /^\s*[01]\s*$/.test(current) ? (now ? '1' : '0') : String(now)
    },
    mark: (value) => {
      const now = is(value)
      if (now === undefined) return false
      let box = kidOf(node, 'checked')
      if (!box) {
        box = el(`${prefixOf(node.q)}checked`, {})
        node.c.unshift(box)
        node.self = false
      }
      return set(box, 'val', now ? '1' : '0')
    },
  }
}

const TEXT: Form = { shown: (value) => value, stored: (text) => text, mark: () => false }

export const formOf = (kind: Kind, node: RNode): Form => (kind === 'list' ? list(node) : kind === 'date' ? date(node) : kind === 'checkbox' ? checkbox(node) : TEXT)
