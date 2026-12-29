/**
 * What a save leaves out of a Word document once it was deleted: footnotes and endnotes no reference names, the
 * relationships a part no longer names (of a picture, a link, a chart…), the parts nothing leads to then, and, where the
 * pages changed, the package's thumbnail.
 *
 * Nothing is noted while editing: a save compares the copy of the package it writes with the file as it was opened, so
 * what undo (or a collaborator) brought back is kept, and what the file itself left unused stays. (A room's copies all
 * open the same upload, so they all drop the same.)
 */
import { OpcPackage, relsPathFor, type Rel } from '../opc'
import { drawingsOf, dropThumbnail, namedIn } from '../pptx/prune'
import { isNode, kidsOf, local, getAttr, parseRaw, rootEl, serialize } from '../raw'

/** what a document has beside its text, and is never dropped whatever names it */
const ALWAYS_KEPT = /\/(settings|styles|numbering|fontTable|theme)$/

const noteIds = (xml: string, kind: string) =>
  new Set([...xml.matchAll(new RegExp(`<(?:[\\w.-]+:)?${kind}Reference(?=[\\s/>])[^>]*?\\s(?:[\\w.-]+:)?id\\s*=\\s*["'](-?\\d+)["']`, 'g'))].map((m) => m[1]))

/** takes out of the notes part the notes that the file's body referred to and the body to be saved does not */
async function dropNotes(pkg: OpcPackage, file: OpcPackage, mainPath: string) {
  const was = await file.text(mainPath)
  const now = await pkg.text(mainPath)
  for (const kind of ['footnote', 'endnote']) {
    const left = noteIds(now, kind)
    const gone = new Set([...noteIds(was, kind)].filter((id) => !left.has(id)))
    if (!gone.size) continue
    for (const r of (await pkg.rels(mainPath)).values()) {
      if (r.external || !r.type.endsWith(`/${kind}s`) || !pkg.has(r.target)) continue
      const nodes = parseRaw(await pkg.text(r.target))
      const root = rootEl(nodes)!
      const n = root.c.length
      // (a separator has a type of its own, and no reference)
      root.c = root.c.filter((c) => !(isNode(c) && local(c.q) === kind && gone.has(getAttr(c, 'id', true) ?? '') && (getAttr(c, 'type', true) ?? 'normal') === 'normal'))
      if (root.c.length !== n) pkg.setPart(r.target, serialize(nodes))
    }
  }
}

/** `pkg`: the package a save is about to write (a copy of the document's), with its parts as they are saved */
export async function dropUnused(pkg: OpcPackage, mainPath: string): Promise<void> {
  if (!pkg.dirty) return
  const file = new OpcPackage(pkg.zip)
  const touched = (p: string) => pkg.changed(p) !== undefined || pkg.changed(relsPathFor(p)) !== undefined
  if (touched(mainPath) && file.has(mainPath)) await dropNotes(pkg, file, mainPath)
  // the package's thumbnail is a picture of the first page as it was: it may show what was deleted since (as slides do)
  for (const part of pkg.paths()) {
    if (!(part === mainPath || /\/(header|footer)\d*\.xml$/i.test(part)) || pkg.changed(part) === undefined) continue
    if (file.has(part) && (await file.text(part)) === (await pkg.text(part))) continue
    await dropThumbnail(pkg)
    break
  }
  const cut: [part: string, ids: string[]][] = []
  for (const part of pkg.paths()) {
    if (!touched(part) || !pkg.has(relsPathFor(part))) continue
    const rels = await pkg.rels(part)
    if (!rels.size) continue
    const before = file.has(part) ? namedIn(await file.text(part)) : new Set<string>()
    const had = await file.rels(part)
    const now = namedIn(await pkg.text(part))
    // Of the file's relationships, those its XML named (many are never named: styles, numbering, settings…). Of the
    // ones added since, pictures and links, which are only ever there to be named.
    const unused = (r: Rel) => !now.has(r.id) && !ALWAYS_KEPT.test(r.type) && (had.has(r.id) ? before.has(r.id) : /\/(image|hyperlink)$/.test(r.type))
    const out = new Set([...rels.values()].filter(unused).map((r) => r.id))
    if (!out.size) continue
    // (a diagram's drawing is named by its data, not by the part that shows it)
    for (const id of await drawingsOf(pkg, rels, out)) out.add(id)
    cut.push([part, [...out]])
  }
  if (!cut.length) return
  await pkg.dropOrphaned(async () => {
    for (const [part, ids] of cut) await pkg.removeRels(part, ids)
  })
  // (a part that had no relationships part, and has none again, is as it was)
  for (const [part] of cut) {
    const rp = relsPathFor(part)
    if (pkg.has(rp) && !pkg.zip.has(rp) && !kidsOf(rootEl(parseRaw(await pkg.text(rp))), 'Relationship').length) pkg.setPart(rp, null)
  }
}
