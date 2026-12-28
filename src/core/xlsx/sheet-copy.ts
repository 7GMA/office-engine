/**
 * What a copy of a sheet has of the original's relationships. One rule for each of them: the part is copied and related
 * to the copy, or shared where one part may serve two sheets, or what refers to it goes. No `r:id` of the copy is left
 * without its relationship, which Excel reports as damage.
 */
import { dirOf, relativeTarget, relsPathFor, resolvePath, type OpcPackage } from '../opc'
import { getAttr, isNode, kidsOf, local, parseRaw, rootEl, serialize, setAttr, type RChild, type RNode } from '../raw'
import { relIdsIn, relPrefixes } from '../pptx/prune'

/** a part of one sheet's own: the copy gets its own (drawings, comments, tables… are not copied, and go) */
const COPIED = new Set(['printerSettings', 'customProperty'])
/** a part any number of sheets may name: the picture behind the cells */
const SHARED = new Set(['image'])

/** what stays of an element without the relationship it names: itself, where the id is not required of it */
const optional = (n: RNode) => local(n.q) === 'pageSetup' || (local(n.q) === 'hyperlink' && getAttr(n, 'location') !== undefined)

const ROWS = /<(?:[\w.-]+:)?sheetData\b[^>]*?(?:\/>|>[\s\S]*<\/(?:[\w.-]+:)?sheetData>)/
const HELD = '<!--rows-->'

/** whether `n` holds an element: the empty fallback of an mc:AlternateContent is none */
const holds = (n: RNode): boolean => n.c.some((c) => isNode(c) && (local(c.q) !== 'Fallback' || c.c.some(isNode)))

/** takes what names a relationship that is not `kept` out of `n`, and what holds nothing without it */
function unlink(n: RNode, prefixes: Set<string>, kept: (id: string) => boolean) {
  n.c = n.c.filter((c) => {
    if (!isNode(c)) return true
    for (const m of c.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
      if (!prefixes.has(m[1]) || kept(m[3] ?? m[4] ?? '')) continue
      if (!optional(c)) return false
      setAttr(c, `${m[1]}:${m[2]}`, undefined)
    }
    const had = holds(c)
    unlink(c, prefixes, kept)
    // (a list of nothing but what went, or the branch of an mc:AlternateContent that wrapped it)
    return !had || holds(c)
  })
}

/**
 * Relates the copy at `to` of the sheet at `from` to what it has of the original's, and returns `xml`, the copy's,
 * without what refers to the rest.
 */
export async function copySheetRels(pkg: OpcPackage, from: string, to: string, xml: string): Promise<string> {
  const prefixes = relPrefixes(xml)
  const rows = ROWS.exec(xml)?.[0]
  const nodes: RChild[] = parseRaw(rows ? xml.replace(rows, () => HELD) : xml)
  const root = rootEl(nodes)
  if (!root) return xml
  const path = relsPathFor(from)
  const rels = pkg.has(path) ? parseRaw(await pkg.text(path)) : undefined
  const list = rels ? kidsOf(rootEl(rels), 'Relationship') : []
  const targetOf = (r: RNode) => resolvePath(dirOf(from), getAttr(r, 'Target') ?? '')
  const external = (r: RNode) => getAttr(r, 'TargetMode') === 'External'
  const type = (r: RNode) => (getAttr(r, 'Type') ?? '').split('/').pop()!
  const usable = new Set(list.filter((r) => external(r) || ((COPIED.has(type(r)) || SHARED.has(type(r))) && pkg.has(targetOf(r)))).map((r) => getAttr(r, 'Id')!))
  unlink(root, prefixes, (id) => usable.has(id))
  const named = relIdsIn(root, prefixes)
  const own = list.filter((r) => named.has(getAttr(r, 'Id')!))
  if (own.length) {
    for (const r of own) {
      if (external(r)) continue
      const target = targetOf(r)
      setAttr(r, 'Target', relativeTarget(dirOf(to), COPIED.has(type(r)) ? await pkg.clonePart(target, () => false) : target))
    }
    const holder = rootEl(rels!)!
    holder.c = own
    pkg.setPart(relsPathFor(to), serialize(rels!))
  }
  const out = serialize(nodes)
  return rows ? out.replace(HELD, () => rows) : out
}
