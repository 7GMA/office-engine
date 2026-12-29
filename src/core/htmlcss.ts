/**
 * The little of CSS the HTML reader takes besides an element's look (see html.ts): what a browser would not show, where
 * a paragraph of a file stands, and which rules of a style sheet are for an element of a paste.
 */

/** what the reading needs of an element */
export interface Styled {
  readonly tagName: string
  getAttribute(name: string): string | null
  readonly childNodes?: ArrayLike<{ readonly nodeType: number }>
}

const PROPS = /display|visibility/i

/** one compound selector of a tag, classes and ids: `p`, `.a`, `#b`, `div.a.b` */
const SIMPLE = /^(\*|[A-Za-z][\w-]*)?((?:[.#][\w-]+)*)$/

/** what says whether an element is shown (`mso-hide` does not: Outlook alone goes by it, and mails put it on what all others are to show) */
type Prop = 'display' | 'visibility'

/** a value of one of them, and how much it counts against another: `!important`, the style attribute, the selector, the place */
interface Said {
  prop: Prop
  value: string
  weight: number
}

const IMPORTANT = 1e12
const INLINE = 1e11

function declarations(css: string, weight: number): Said[] {
  const out: Said[] = []
  if (!PROPS.test(css)) return out
  for (const d of css.split(';')) {
    const m = /^\s*(display|visibility)\s*:\s*([\w-]+)[^!]*(!\s*important)?\s*$/i.exec(d)
    if (m) out.push({ prop: m[1].toLowerCase() as Prop, value: m[2].toLowerCase(), weight: weight + (m[3] ? IMPORTANT : 0) })
  }
  return out
}

/** whether the value takes an element off the page */
const off = (x: Said) => x.value === (x.prop === 'display' ? 'none' : 'hidden')

interface Rule {
  tag?: string
  parts: string[]
  said: Said[]
}

/** the rules of a style sheet, and whether each stands in an `@` rule (a `@media` query: on some screens only) */
function rulesOf(css: string, each: (selectors: string, body: string, inAt: boolean) => void): void {
  const text = css.replace(/\/\*[\s\S]*?(?:\*\/|$)|<!--|-->/g, ' ')
  let depth = 0
  let at = 0
  /** the depth an `@` rule was opened at; -1: in none */
  let inside = -1
  let head = ''
  for (let i = 0; i < text.length; i++) {
    const c = text[i]
    if (c === '{') {
      head = text.slice(at, i).trim()
      if (inside < 0 && head.startsWith('@')) inside = depth
      depth++
      at = i + 1
    } else if (c === '}') {
      if (head && !head.startsWith('@')) each(head, text.slice(at, i), inside >= 0)
      head = ''
      depth--
      if (depth <= inside) inside = -1
      at = i + 1
    } else if (c === ';' && !head) at = i + 1 // `@import …;`
  }
}

/** how exact a selector of one element is, before its place in the page: ids, then classes, then the tag */
const exact = (tag: string | undefined, parts: string[]) => parts.reduce((n, p) => n + (p[0] === '#' ? 1e8 : 1e6), tag ? 1e5 : 0)

/** what an element is found by: its id, a class, or its tag */
const keyOf = (compound: string): string | undefined => /[.#][\w-]+/.exec(compound)?.[0] ?? /^[A-Za-z][\w-]*/.exec(compound)?.[0].toUpperCase()

/** what the selectors of one element can find an element by: its tag, '' (any), its classes and its id */
function keys(el: Styled): string[] {
  const out = [el.tagName, '']
  for (const c of (el.getAttribute('class') ?? '').split(/\s+/)) if (c) out.push('.' + c)
  const id = el.getAttribute('id')
  if (id) out.push('#' + id)
  return out
}

/**
 * The rules of a paste's style sheets that are for an element, by tag, classes and id: what they say (the text between
 * the braces), the one that counts most last. Undefined when the sheets hold no such rule. Those in a `@` rule, and
 * those whose selector asks more than the element itself can answer, are left out.
 */
export function rulesFor(sheets: string[]): ((el: Styled) => string[]) | undefined {
  const rules = new Map<string, { tag?: string; parts: string[]; body: string; weight: number }[]>()
  let order = 0
  for (const css of sheets) {
    rulesOf(css, (selectors, body, inAt) => {
      if (inAt || !body.trim()) return
      order++
      for (const selector of selectors.split(',')) {
        const text = selector.trim()
        const s = SIMPLE.exec(text)
        if (!s || !text) continue
        const tag = s[1] && s[1] !== '*' ? s[1].toUpperCase() : undefined
        const parts = s[2].match(/[.#][\w-]+/g) ?? []
        const key = parts[0] ?? tag ?? ''
        const rule = { tag, parts, body, weight: exact(tag, parts) + order }
        const had = rules.get(key)
        if (had) had.push(rule)
        else rules.set(key, [rule])
      }
    })
  }
  if (!rules.size) return undefined
  return (el) => {
    const has = new Set(keys(el))
    const found = [...has].flatMap((key) => (rules.get(key) ?? []).filter((r) => (!r.tag || r.tag === el.tagName) && r.parts.every((p) => has.has(p))))
    return found.sort((a, b) => a.weight - b.weight).map((r) => r.body)
  }
}

/**
 * Whether an element of the page is shown, by its attributes and the page's style sheets: what is surely not shown is
 * said so. A rule that cannot be judged here (a selector with more than one element in it, a `@media` query) hides
 * nothing, and what it may show is shown.
 */
export function hiddenBy(sheets: string[]): (el: Styled) => boolean {
  const rules = new Map<string, Rule[]>()
  /** what rules that cannot be judged may show, by what the elements they are for are found by ('': any) */
  const may = new Map<string, Said[]>()
  const add = <T>(map: Map<string, T[]>, key: string, value: T) => {
    const had = map.get(key)
    if (had) had.push(value)
    else map.set(key, [value])
  }
  let order = 0
  for (const css of sheets) {
    rulesOf(css, (selectors, body, inAt) => {
      const said = declarations(body, 0)
      if (!said.length) return
      order++
      for (const selector of selectors.split(',')) {
        const text = selector.trim()
        const s = SIMPLE.exec(text)
        if (s && text && !inAt) {
          const tag = s[1] && s[1] !== '*' ? s[1].toUpperCase() : undefined
          const parts = s[2].match(/[.#][\w-]+/g) ?? []
          const spec = exact(tag, parts) + order
          add(rules, parts[0] ?? tag ?? '', { tag, parts, said: said.map((x) => ({ ...x, weight: x.weight + spec })) })
          continue
        }
        const shows = said.filter((x) => !off(x))
        const key = keyOf(text.split(/[\s>+~]+/).at(-1)!.replace(/::?[\w-]+(?:\([^)]*\))?|\[[^\]]*\]/g, '')) ?? ''
        for (const x of shows) add(may, key, x)
      }
    })
  }
  /** what each property comes to for the element */
  const styleOf = (el: Styled): Map<Prop, Said> => {
    const out = new Map<Prop, Said>()
    const take = (x: Said) => {
      const had = out.get(x.prop)
      if (!had || x.weight >= had.weight) out.set(x.prop, x)
    }
    if (el.getAttribute('hidden') !== null) take({ prop: 'display', value: 'none', weight: -1 })
    if (rules.size) {
      const has = new Set(keys(el))
      for (const key of has) for (const r of rules.get(key) ?? []) if ((!r.tag || r.tag === el.tagName) && r.parts.every((p) => has.has(p))) r.said.forEach(take)
    }
    const style = el.getAttribute('style')
    if (style) declarations(style, INLINE).forEach(take)
    return out
  }
  const mayShow = (el: Styled, was: Said) =>
    !!may.size && keys(el).some((key) => may.get(key)?.some((x) => x.prop === was.prop && (x.weight >= IMPORTANT || was.weight < INLINE)))
  /** whether something in an element that is not visible makes itself so again */
  const seen = new WeakMap<Styled, boolean>()
  const showsAgain = (el: Styled): boolean => {
    let found = seen.get(el)
    if (found === undefined) {
      found = Array.from(el.childNodes ?? []).some((k) => {
        if (k.nodeType !== 1) return false
        const child = k as unknown as Styled
        const v = styleOf(child).get('visibility')
        return v?.value === 'visible' || (!v && showsAgain(child))
      })
      seen.set(el, found)
    }
    return found
  }
  return (el) => {
    // (a page hides its body until a script has run: what it holds is what there is to read)
    if (el.tagName === 'BODY' || el.tagName === 'HTML') return false
    for (const x of styleOf(el).values()) {
      if (!off(x) || mayShow(el, x)) continue
      if (x.prop !== 'visibility' || !showsAgain(el)) return true
    }
    return false
  }
}

export type Align = 'left' | 'center' | 'right' | 'justify'

/** where a block stands: how its lines are aligned ('' as they come), and how far in, in points */
export interface Place {
  align: Align | ''
  indent: number
}

export const NOWHERE: Place = { align: '', indent: 0 }

/** elements whose margin is not the text's indent: a list's and a quote's are theirs */
const NO_INDENT = new Set(['BODY', 'HTML', 'UL', 'OL', 'LI', 'TABLE', 'TBODY', 'THEAD', 'TFOOT', 'TR', 'TD', 'TH', 'BLOCKQUOTE'])

const PT: Record<string, number> = { pt: 1, px: 0.75, in: 72, cm: 28.35, mm: 2.835, pc: 12, em: 11, rem: 12, '': 0.75 }

/** the place an element gives what it holds, inside `outer` */
export function placeOf(el: Styled, outer: Place): Place {
  const style = el.getAttribute('style') ?? ''
  const said = /(?:^|;)\s*text-align\s*:\s*(left|center|right|justify|start)\b/i.exec(style)?.[1] ?? (el.tagName === 'CENTER' ? 'center' : /^(?:left|center|right|justify)$/i.exec(el.getAttribute('align') ?? '')?.[0])
  // (a table's `align` moves the table, not its text)
  const align = said && el.tagName !== 'TABLE' ? (said.toLowerCase().replace('start', 'left') as Align) : outer.align
  let indent = outer.indent
  if (!NO_INDENT.has(el.tagName) && /margin|padding/i.test(style)) {
    for (const side of ['margin', 'padding']) {
      const v = new RegExp(`(?:^|;)\\s*${side}-left\\s*:\\s*(\\d*\\.?\\d+)(pt|px|in|cm|mm|pc|em|rem)?`, 'i').exec(style)
      if (v) indent += Number(v[1]) * PT[(v[2] ?? '').toLowerCase()]
    }
  }
  return align === outer.align && indent === outer.indent ? outer : { align, indent }
}
