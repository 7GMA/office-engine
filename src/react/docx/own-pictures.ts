import type { Inline } from '../../core/docx/types'
import type { DocumentClient } from '../../core/worker/client'

/**
 * A picture of this document on the clipboard. The page shows it from a `blob:` address, which says nothing of what it
 * is in the document, so the `<img>` carries a key: what a copy or cut of it kept (see `DocxEditor.remember`) is what a
 * paste puts in, the same part of the document with all it has (its SVG, its cut, where it floats).
 */
const tokens = new WeakMap<object, string>()

const tokenOf = (client: object): string => {
  let token = tokens.get(client)
  if (!token) tokens.set(client, (token = Math.random().toString(36).slice(2, 10)))
  return token
}

/** `client`: the document open; a key made for another one is not met in it */
export const pictureKey = (client: object, x: Extract<Inline, { t: 'img' }>): string => `${tokenOf(client)} ${JSON.stringify([x.target, x.rid, x.src, x.w, x.h, x.alt])}`

/**
 * The key of a footnote's mark, where a paste puts it in as that again: in a Markdown document, whose footnotes may
 * have several marks (in a Word file each reference has a note of its own). On the clipboard it is the mark's number.
 */
export const footnoteKey = (client: DocumentClient, x: Inline): string | undefined =>
  x.t === 'ref' && x.note?.[0] === 'foot' && x.src && client.info?.imported === 'markdown' ? `${tokenOf(client)} ${JSON.stringify([x.note, x.src])}` : undefined
