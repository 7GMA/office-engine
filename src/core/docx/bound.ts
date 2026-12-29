/**
 * Content controls bound to a value kept elsewhere in the file (`w:dataBinding`): a document property, or an element or
 * attribute of a custom XML part. The text in the body is a copy, and the value is what counts: a control shows it when
 * the file is opened, and a text changed in one is written there when the file is saved. Plain text controls (`w:text`)
 * only: a date, a list or rich text says its value in another form than it shows.
 */
import { relOfType, relsOfType, type OpcPackage, type Rels } from '../opc'
import { clone, el, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, textContent, type RNode } from '../raw'
import { textContentXml } from './run-text'

/** the ids Word gives the parts of the properties */
const CORE_ID = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}'
const APP_ID = '{6668398D-A668-4E3E-A5EB-62B293D839F1}'
/** what is read for values at most, in characters: of one part and of all */
const PART_MAX = 4_000_000
const ALL_MAX = 16_000_000

interface Store {
  path: string
  id?: string
  /** a part of properties: one the file does not have yet can be added */
  props?: true
  text: string
  root?: RNode
}
/** a place a control is bound to */
interface Place {
  key: string
  store: Store
  /** the way from the root of the part to the element, as places among the children; undefined: the property is not there yet */
  at?: number[]
  attr?: string
  add?: { ns?: string; name: string }
  value: string
}

const xmlns = (n: RNode, prefix: string) => getAttr(n, prefix ? `xmlns:${prefix}` : 'xmlns')
const STEP = /^(?:([^:@[\]()*]+):)?([^:@[\]()]+)(?:\[(\d{1,6})\])?$/

/** the text of an element that holds nothing but text */
function textOf(n: RNode): string | undefined {
  if (n.c.some(isNode)) return undefined
  return n.c.map((c) => (typeof c === 'string' && c.startsWith('<![CDATA[') ? c.slice(9, -3) : textContent(c))).join('')
}

/**
 * Follows an XPath of the kind Word writes, `/ns0:data[1]/ns0:client[1]`, with an attribute or `text()` at its end; no
 * other is followed.
 */
function follow(store: Store, xpath: string, mappings: string): Place | undefined {
  const root = (store.root ??= rootEl(parseRaw(store.text)))
  if (!root) return undefined
  const spaces = new Map([...mappings.matchAll(/xmlns:([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1], m[2] ?? m[3]]))
  const steps = xpath.trim().replace(/\/text\(\)(?:\[1\])?$/, '').split('/')
  if (steps.shift() !== '' || !steps.length || steps.length > 64) return undefined
  const attr = steps[steps.length - 1].startsWith('@') ? steps.pop()!.slice(1) : undefined
  /** the elements around the ones looked at */
  const scope: RNode[] = []
  const nsOf = (n: RNode) => {
    const p = prefixOf(n.q).slice(0, -1)
    for (let i = scope.length; i >= 0; i--) {
      const v = xmlns(i === scope.length ? n : scope[i], p)
      if (v !== undefined) return v
    }
    return ''
  }
  const at: number[] = []
  let node: RNode | undefined
  for (const [i, step] of steps.entries()) {
    const m = STEP.exec(step)
    if (!m) return undefined
    const [, prefix, name, nth] = m
    // (a prefix nothing says the namespace of: the name alone)
    const ns = prefix === undefined ? '' : spaces.get(prefix)
    if (node) scope.push(node)
    const list = node ? node.c : [root]
    let left = Number(nth ?? 1)
    const k = list.findIndex((c) => isNode(c) && (name === '*' || (local(c.q) === name && (ns === undefined || nsOf(c) === ns))) && !--left)
    if (k < 0) {
      if (!store.props || i !== 1 || i !== steps.length - 1 || attr || (nth && nth !== '1')) return undefined
      return { key: `${store.path}+${ns ?? ''}:${name}`, store, add: { ns, name }, value: '' }
    }
    node = list[k] as RNode
    if (i) at.push(k)
  }
  if (!node) return undefined
  const key = `${store.path}#${at.join('.')}`
  if (attr !== undefined) {
    const own = getAttr(node, attr) ?? (attr.includes(':') ? getAttr(node, attr.slice(attr.indexOf(':') + 1), true) : undefined)
    return own === undefined ? undefined : { key: `${key}@${attr}`, store, at, attr, value: own }
  }
  const value = textOf(node)
  return value === undefined ? undefined : { key, store, at, value: store.props ? value.replace(/_x000[dD]_\n?/g, '\n') : value }
}

/** the way to a node of the tree `root` */
const nodeAt = (root: RNode, at: number[]) => at.reduce((n, k) => n.c[k] as RNode, root)

const TAG = /<!--[^]*?-->|<!\[CDATA\[[^]*?\]\]>|<(\/?)((?:[\w.-]+:)?)sdt(?=[\s>])(?:"[^"]*"|'[^']*'|[^"'>])*>/g

/** the controls of `xml` that are bound and of plain text, in document order; none inside another */
function controls(xml: string): { from: number; to: number; node: RNode }[] {
  if (!xml.includes('dataBinding')) return []
  const spans: { from: number; to: number }[] = []
  const open: { from: number; to: number }[] = []
  for (const m of xml.matchAll(TAG)) {
    if (m[2] === undefined) continue
    if (m[1]) {
      const s = open.pop()
      if (s) s.to = m.index + m[0].length
    } else {
      const s = { from: m.index, to: 0 }
      spans.push(s)
      open.push(s)
    }
  }
  const out: { from: number; to: number; node: RNode }[] = []
  let done = 0
  for (const { from, to } of spans) {
    if (!to || from < done) continue
    const own = xml.slice(from, to)
    // (looked for in the control itself: one without a content would have all the rest gone through)
    const pr = own.slice(0, Math.max(0, own.indexOf('sdtContent')))
    if (!pr.includes('dataBinding') || !/<(?:[\w.-]+:)?text(?=[\s/>])/.test(pr)) continue
    const node = rootEl(parseRaw(own))
    const props = kidOf(node, 'sdtPr')
    if (!node || !kidOf(props, 'dataBinding') || !kidOf(props, 'text')) continue
    out.push({ from, to, node })
    done = to
  }
  return out
}

const GONE = new Set(['del', 'moveFrom'])
const CHARS: Record<string, string> = { tab: '\t', ptab: '\t', br: '\n', cr: '\n', noBreakHyphen: '\u2011', softHyphen: '\u00AD' }
/** what a control of plain text does not hold: its text is not one value then */
const MORE = new Set(['drawing', 'pict', 'object', 'fldChar', 'fldSimple', 'tbl', 'sdt', 'oMath', 'oMathPara', 'AlternateContent', 'ruby', 'footnoteReference', 'endnoteReference', 'sym'])

/** the text a control shows; undefined: it holds more than text */
function shownIn(control: RNode): string | undefined {
  let text = ''
  let paras = 0
  const walk = (n: RNode): boolean =>
    kidsOf(n).every((c) => {
      const name = local(c.q)
      if (MORE.has(name)) return false
      if (GONE.has(name) || name === 'rPr' || name === 'pPr') return true
      if (name === 't') text += textContent(c)
      else if (local(n.q) === 'r' && CHARS[name]) text += CHARS[name]
      else {
        if (name === 'p' && paras++) text += '\n'
        return walk(c)
      }
      return true
    })
  const content = kidOf(control, 'sdtContent')
  return !content || !walk(content) ? undefined : isPrompt(control) ? '' : text
}

/** the control shows its prompt, not a value */
const isPrompt = (control: RNode) => {
  const mark = kidOf(kidOf(control, 'sdtPr'), 'showingPlcHdr')
  return !!mark && !/^(0|false|off)$/.test(getAttr(mark, 'val', true) ?? '')
}

/** puts `text` in the place of what the control holds, in the look of its first run; false: it has no place for it */
function show(control: RNode, text: string): boolean {
  const content = kidOf(control, 'sdtContent')!
  const pr = kidOf(control, 'sdtPr')!
  const all: RNode[] = []
  const collect = (n: RNode, name: string): RNode[] => {
    for (const c of kidsOf(n)) {
      if (local(c.q) === name) all.push(c)
      else collect(c, name)
    }
    return all.splice(0)
  }
  const paras = collect(content, 'p')
  if (!paras.length && kidsOf(content).some((c) => local(c.q) === 'tc' || local(c.q) === 'tr')) return false
  if (paras.length > 1 && paras.some((p) => !content.c.includes(p))) return false
  const holder = paras[0] ?? content
  const prompt = isPrompt(control)
  const look = prompt ? kidOf(pr, 'rPr') : kidOf(collect(holder, 'r').find((r) => kidOf(r, 't')) ?? kidsOf(holder, 'r')[0], 'rPr')
  if (prompt) removeKids(pr, 'showingPlcHdr')
  const W = prefixOf(content.q)
  const run = el(`${W}r`, {}, [...(look ? [clone(look)] : []), ...parseRaw(textContentXml(text, W))])
  const kept = (n: RNode['c'][number]) => isNode(n) && (local(n.q) === 'pPr' || /Range(Start|End)$|^bookmark(Start|End)$/.test(local(n.q)))
  const first = holder.c.findIndex((c) => !kept(c))
  const before = first < 0 ? holder.c : holder.c.slice(0, first)
  holder.c = [...before, run, ...holder.c.slice(before.length).filter(kept)]
  holder.self = false
  content.self = false
  const others = new Set(paras.slice(1))
  content.c = content.c.filter((c) => !others.has(c as RNode))
  return true
}

export class BoundText {
  /** the texts the controls of the body showed as opened, by their places: another one was typed */
  private opened = new Map<string, Set<string>>()

  /** the places found so far, by what the controls say of them (each save asks for them again) */
  private places = new Map<string, Place | undefined>()

  private constructor(private stores: Store[]) {}

  /** the parts of a document that hold such values */
  static async read(pkg: OpcPackage, rels: Rels): Promise<BoundText | undefined> {
    const stores: Store[] = []
    let left = ALL_MAX
    const add = async (path: string, more: Omit<Store, 'path' | 'text'>) => {
      const text = pkg.has(path) ? await pkg.text(path).catch(() => '') : ''
      if (!text || text.length > PART_MAX || (left -= text.length) < 0) return
      stores.push({ path, text, ...more })
    }
    try {
      const top = await pkg.rels('')
      const core = relOfType(top, 'core-properties')
      const app = relOfType(top, 'extended-properties')
      if (core && !core.external) await add(core.target, { id: CORE_ID, props: true })
      if (app && !app.external) await add(app.target, { id: APP_ID, props: true })
      for (const r of relsOfType(rels, 'customXml')) {
        if (r.external || left < 0) continue
        const about = relOfType(await pkg.rels(r.target), 'customXmlProps')
        const said = about && !about.external && pkg.has(about.target) ? rootEl(parseRaw(await pkg.text(about.target))) : undefined
        await add(r.target, { id: said && getAttr(said, 'itemID', true)?.toUpperCase() })
      }
    } catch (e) {
      console.warn('[office-engine] bound values not read:', (e as Error).message)
    }
    return stores.length ? new BoundText(stores) : undefined
  }

  private placeOf(control: RNode): Place | undefined {
    const b = kidOf(kidOf(control, 'sdtPr'), 'dataBinding')!
    const xpath = getAttr(b, 'xpath', true)
    if (!xpath) return undefined
    const id = getAttr(b, 'storeItemID', true)?.toUpperCase()
    const mappings = getAttr(b, 'prefixMappings', true) ?? ''
    const key = JSON.stringify([id, xpath, mappings])
    if (this.places.has(key)) return this.places.get(key)
    let place: Place | undefined
    for (const s of this.stores) if ((!id || s.id === id) && (place = follow(s, xpath, mappings))) break
    this.places.set(key, place)
    return place
  }

  /**
   * `xml` with each bound control showing its value, or that of `values` where given (those of no other place are left).
   * An empty value leaves the text there is. `note`: what they show then is what was opened.
   */
  fill(xml: string, note = false, values?: Map<string, { value: string }>): string {
    let out = ''
    let done = 0
    for (const { from, to, node } of controls(xml)) {
      const place = this.placeOf(node)
      const was = place && shownIn(node)
      if (!place || was === undefined) continue
      let value = values ? values.get(place.key)?.value : place.value || undefined
      const text = kidOf(kidOf(node, 'sdtPr'), 'text')!
      if (value !== undefined) value = value.replace(/\r\n?/g, '\n')
      // (a control of one line shows a line break as a space)
      if (value !== undefined && !/^(1|true|on)$/.test(getAttr(text, 'multiLine', true) ?? '')) value = value.replace(/\n/g, ' ')
      const put = value !== undefined && value !== was && show(node, value)
      if (note) {
        const seen = this.opened.get(place.key)
        const now = put ? value! : was
        if (seen) seen.add(now)
        else this.opened.set(place.key, new Set([now]))
      }
      if (!put) continue
      out += xml.slice(done, from) + serialize(node)
      done = to
    }
    return done ? out + xml.slice(done) : xml
  }

  /** Writes what was typed in the controls of the body of `pkg` to their places, and shows it in the others bound to them. */
  async save(pkg: OpcPackage, mainPath: string): Promise<void> {
    if (!this.opened.size) return
    const body = await pkg.text(mainPath)
    const typed = new Map<string, Place>()
    for (const { node } of controls(body)) {
      const place = this.placeOf(node)
      const text = place && shownIn(node)
      if (text === undefined || typed.has(place!.key) || (this.opened.get(place!.key)?.has(text) ?? true)) continue
      typed.set(place!.key, { ...place!, value: text })
    }
    if (!typed.size) return
    const roots = new Map<Store, { nodes: ReturnType<typeof parseRaw>; root: RNode }>()
    // (those added go behind the rest: the ways to the others stay)
    for (const p of typed.values()) {
      let x = roots.get(p.store)
      if (!x) {
        const nodes = parseRaw(p.store.text)
        roots.set(p.store, (x = { nodes, root: rootEl(nodes)! }))
      }
      if (p.add) {
        const { ns, name } = p.add
        const prefix = [...x.root.a.matchAll(/xmlns:([^\s=]+)\s*=\s*["']([^"']*)["']/g)].find((m) => m[2] === ns)?.[1]
        const plain = !ns || xmlns(x.root, '') === ns
        x.root.c.push(el(plain ? name : `${prefix ?? 'v'}:${name}`, plain || prefix ? {} : { 'xmlns:v': ns }, [escText(p.value)]))
        x.root.self = false
        continue
      }
      const node = nodeAt(x.root, p.at!)
      if (p.attr !== undefined) setAttr(node, getAttr(node, p.attr) !== undefined ? p.attr : p.attr.slice(p.attr.indexOf(':') + 1), p.value)
      else {
        node.c = p.value ? [escText(p.value)] : []
        node.a = node.a.replace(/\s+[\w.-]+:nil\s*=\s*(?:"[^"]*"|'[^']*')/, '')
        node.self = !p.value
      }
    }
    for (const [store, { nodes }] of roots) pkg.setPart(store.path, serialize(nodes))
    const again = async (path: string, xml: string) => {
      const now = this.fill(xml, false, typed)
      if (now !== xml) pkg.setPart(path, now)
    }
    await again(mainPath, body)
    for (const r of (await pkg.rels(mainPath)).values()) if (!r.external && /\/(header|footer)$/.test(r.type) && pkg.has(r.target)) await again(r.target, await pkg.text(r.target))
  }
}
