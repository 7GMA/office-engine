/**
 * `assertPackageClosed(blob)`: an Office package after an edit must be closed under its relationships. Every XML
 * part is well-formed. No
 * relationship targets a part that is not there, no `r:id` in any XML part is missing from the part's relationships,
 * every part has a content type (and no content type names a part that is gone), and no part is out of reach of the
 * package root. With `original` (the file before the edit), the parts that were already out of reach there are left
 * alone: a tool that left a stray file in a package is not what a test of an edit is about.
 */
import { strFromU8, unzipSync } from 'fflate'

/** the namespaces of relationship ids (`r:id`), Strict Open XML's too */
const REL_NS = ['http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships']

export type Unzipped = Record<string, Uint8Array>

export async function unzipBlob(blob: Blob | Uint8Array): Promise<Unzipped> {
  return unzipSync(blob instanceof Uint8Array ? blob : new Uint8Array(await blob.arrayBuffer()))
}

const resolve = (base: string, target: string) => {
  if (target.startsWith('/')) return target.slice(1)
  const out = base ? base.split('/') : []
  for (const seg of target.split('/')) {
    if (seg === '..') out.pop()
    else if (seg && seg !== '.') out.push(seg)
  }
  return out.join('/')
}
const ownerOf = (rels: string) => {
  const m = /^(?:(.*)\/)?_rels\/(.*)\.rels$/.exec(rels)
  return m ? (m[1] ? m[1] + '/' : '') + m[2] : undefined
}

interface Rel { id: string; target: string; type: string; external: boolean }
function relsOf(z: Unzipped, part: string): Rel[] {
  const d = part.lastIndexOf('/')
  const rp = (d < 0 ? '' : part.slice(0, d + 1)) + '_rels/' + part.slice(d + 1) + '.rels'
  if (!z[rp]) return []
  const out: Rel[] = []
  for (const m of strFromU8(z[rp]).matchAll(/<Relationship\b([^>]*)>/g)) {
    const a = (n: string) => new RegExp(`\\b${n}\\s*=\\s*"([^"]*)"`).exec(m[1])?.[1] ?? ''
    const external = a('TargetMode') === 'External'
    out.push({ id: a('Id'), type: a('Type'), external, target: external ? a('Target') : resolve(d < 0 ? '' : part.slice(0, d), a('Target')) })
  }
  return out
}

/** the parts reachable from the package root (lower-cased names) */
export function reachable(z: Unzipped, from: string[] = ['']): Set<string> {
  const byLower = new Map(Object.keys(z).map((k) => [k.toLowerCase(), k]))
  const seen = new Set<string>()
  const queue = [...from]
  while (queue.length) {
    for (const r of relsOf(z, queue.pop()!)) {
      const k = r.target.toLowerCase()
      if (r.external || seen.has(k) || !byLower.has(k)) continue
      seen.add(k)
      queue.push(byLower.get(k)!)
    }
  }
  return seen
}

/** why `xml` is not well-formed; undefined when it is. (Elements, attributes and references: what a writer of text gets wrong.) */
export function malformed(xml: string): string | undefined {
  const at = (i: number, why: string) => `${why} at ${i}: ${JSON.stringify(xml.slice(Math.max(0, i - 40), i + 40))}`
  // (a character XML does not have, written as it is or by number)
  const bad = /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.exec(xml)
  if (bad) return at(bad.index, 'a character XML does not have')
  const text = (s: string) => !/&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(s) && !s.includes('<')
  const token = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<\/([^\s<>/]+)\s*>|<([^\s<>/!?]+)((?:\s+[^\s<>/=]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/g
  const open: string[] = []
  let last = 0
  let roots = 0
  for (const m of xml.matchAll(token)) {
    const between = xml.slice(last, m.index)
    if (!text(between) || (!open.length && between.replace(/^\ufeff/, '').trim())) return at(last, 'text that is not XML')
    last = m.index + m[0].length
    if (m[1] !== undefined) {
      if (open.pop() !== m[1]) return at(m.index, `</${m[1]}> closes another element`)
    } else if (m[2] !== undefined) {
      const names = new Set<string>()
      for (const a of m[3].matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
        if (names.has(a[1])) return at(m.index, `the attribute ${a[1]} twice`)
        names.add(a[1])
        if (!text(a[2] ?? a[3])) return at(m.index, `the value of ${a[1]} is not XML`)
      }
      if (!open.length && ++roots > 1) return at(m.index, 'a second root')
      if (!m[4]) open.push(m[2])
    }
  }
  if (xml.slice(last).trim()) return at(last, 'text after the root')
  if (open.length || !roots) return `<${open.at(-1) ?? 'root'}> is not closed`
  return undefined
}

/**
 * How many references of the package's formulas lead nowhere: an edit that deletes nothing must not add one. (A value a
 * formula computed, `<v>#REF!</v>`, is no reference: a formula that reads itself has that one.)
 */
export function lostReferences(z: Unzipped): number {
  return Object.keys(z).reduce((n, p) => (/\.(xml|vml)$/i.test(p) ? n + strFromU8(z[p]).split(/(?<!<(?:\w+:)?v>)#REF!/).length - 1 : n), 0)
}

/** the problems of the package (an empty list: it is closed) */
export function packageProblems(z: Unzipped, original?: Unzipped): string[] {
  const problems: string[] = []
  const lower = new Set(Object.keys(z).map((k) => k.toLowerCase()))
  const isRels = (p: string) => /(^|\/)_rels\/[^/]*\.rels$/.test(p)
  for (const p of Object.keys(z)) {
    if (isRels(p)) {
      const why = malformed(strFromU8(z[p]))
      if (why) problems.push(`${p} is not well-formed: ${why}`)
      const owner = ownerOf(p)!
      if (owner && !lower.has(owner.toLowerCase())) problems.push(`${p} belongs to ${owner}, which is not in the package`)
      const ids = relsOf(z, owner).map((r) => r.id)
      for (const id of new Set(ids.filter((x, i) => ids.indexOf(x) !== i))) problems.push(`${p}: two relationships ${id}`)
      for (const r of relsOf(z, owner)) if (!r.external && !lower.has(r.target.toLowerCase())) problems.push(`${owner}: ${r.id} targets ${r.target}, which is not in the package`)
      continue
    }
    if (/\.xml$/i.test(p)) {
      const why = malformed(strFromU8(z[p]))
      if (why) problems.push(`${p} is not well-formed: ${why}`)
    }
    // every id of the relationships' namespace the part's XML uses is one of its relationships
    if (/\.(xml|vml)$/i.test(p) && p !== '[Content_Types].xml') {
      const xml = strFromU8(z[p])
      const prefixes = [...xml.matchAll(/xmlns:([\w.-]+)\s*=\s*["']([^"']*)["']/g)].filter((m) => REL_NS.includes(m[2])).map((m) => m[1])
      const ids = new Set(relsOf(z, p).map((r) => r.id))
      // (VML names a picture's relationship in Office's own namespace, `o:relid`)
      const named = [...prefixes.map((px) => `${px}:[\\w.-]+`), ...(/\.vml$/i.test(p) ? ['o:relid'] : [])]
      for (const n of named) {
        for (const m of xml.matchAll(new RegExp(`\\s(${n})\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'g'))) {
          const id = m[2] ?? m[3]
          if (id && !ids.has(id)) problems.push(`${p}: ${m[1]}="${id}" is not one of its relationships`)
        }
      }
      // a date left empty is not a date (`xsd:dateTime`): PowerPoint and Excel take such a part for damaged
      if (/comment/i.test(p) && /\s(dT|dt|created)=(""|'')/.test(xml)) problems.push(`${p}: a comment with an empty date`)
    }
  }
  // content types: a type for every part, and no override of a part that is gone
  const ct = z['[Content_Types].xml'] ? strFromU8(z['[Content_Types].xml']) : ''
  const defaults = new Set([...ct.matchAll(/<Default\b[^>]*\bExtension="([^"]*)"/g)].map((m) => m[1].toLowerCase()))
  const overrides = new Set([...ct.matchAll(/<Override\b[^>]*\bPartName="\/?([^"]*)"/g)].map((m) => m[1].toLowerCase()))
  for (const p of Object.keys(z)) {
    if (p === '[Content_Types].xml') continue
    if (!overrides.has(p.toLowerCase()) && !defaults.has((p.split('.').pop() ?? '').toLowerCase())) problems.push(`${p} has no content type`)
  }
  for (const o of overrides) if (!lower.has(o)) problems.push(`[Content_Types].xml: Override of ${o}, which is not in the package`)
  // reach: nothing left behind that the edit made unreachable
  // (what was out of reach in the original is left alone, and what it points at stays with it)
  const was = original ? reachable(original) : undefined
  const stray = original ? Object.keys(z).filter((p) => !isRels(p) && p !== '[Content_Types].xml' && Object.keys(original).some((o) => o.toLowerCase() === p.toLowerCase()) && !was!.has(p.toLowerCase())) : []
  const now = reachable(z, ['', ...stray])
  for (const p of Object.keys(z)) {
    const k = p.toLowerCase()
    if (isRels(p) || k === '[content_types].xml' || now.has(k) || stray.includes(p)) continue
    problems.push(`${p} is out of reach of the package root`)
  }
  return problems
}

export async function assertPackageClosed(blob: Blob | Uint8Array, original?: Blob | Uint8Array): Promise<void> {
  const problems = packageProblems(await unzipBlob(blob), original ? await unzipBlob(original) : undefined)
  if (problems.length) throw new Error('The package is not closed:\n  ' + problems.join('\n  '))
}

/**
 * A saved file after edits that delete nothing: its package is closed (see above), and no formula of it leads nowhere
 * that did not before. `original`: the file the edits were made to.
 */
export async function assertKeptReferences(blob: Blob, original: Blob): Promise<void> {
  await assertPackageClosed(blob, original)
  const [was, now] = [lostReferences(await unzipBlob(original)), lostReferences(await unzipBlob(blob))]
  if (now > was) throw new Error(`${now - was} #REF! more than before`)
}
