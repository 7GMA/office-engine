import type { Block, Paragraph } from './types'

/** what automatic spacing (w:beforeAutospacing, w:afterAutospacing) is, pt: as in HTML */
export const AUTO_SPACE = 14
/** and in a document that adds the spaces up (w:doNotUseHTMLParagraphAutoSpacing) */
const AUTO_ADDED = { before: 5, after: 10 }

/** the block before (`d` -1) or after (1) block `i` of the body: a section's end between them is not one */
export function beside(blocks: readonly Block[], i: number, d: 1 | -1): Block | undefined {
  let k = i + d
  while (blocks[k]?.t === 'sect') k += d
  return blocks[k]
}

/** no space between two paragraphs of one style that leave it out (w:contextualSpacing), nor an automatic one between two items of a list */
const oneStyle = (p: Paragraph, other: Block | undefined) => !!p.ps.contextual && other?.t === 'p' && other.sid === p.sid
const oneList = (p: Paragraph, other: Block | undefined) => p.marker?.list !== undefined && other?.t === 'p' && other.marker?.list === p.marker.list

function ownAfter(p: Paragraph, next: Block | undefined, add: boolean, cell: boolean): number {
  if (oneStyle(p, next)) return 0
  if (!p.ps.afterAuto) return p.ps.after ?? 0
  if (oneList(p, next)) return 0
  if (add) return AUTO_ADDED.after
  return cell && !next && !p.marker ? 0 : AUTO_SPACE
}

function ownBefore(p: Paragraph, prev: Block | undefined, add: boolean): number {
  if (oneStyle(p, prev)) return 0
  if (!p.ps.beforeAuto) return p.ps.before ?? 0
  if (oneList(p, prev)) return 0
  if (add) return AUTO_ADDED.before
  return prev ? AUTO_SPACE : 0
}

/**
 * The space above and below a paragraph (pt), as its neighbours leave it. Between two paragraphs is the larger of the
 * space after the first and the space before the second: the second gives up as much of its own as the first has,
 * also at the top of a page. `add`: the document has the two added up (w:doNotUseHTMLParagraphAutoSpacing). `cell`:
 * `next` undefined is the end of a table cell, where an automatic space is left out, as at the top of a text.
 */
export function spaceOf(p: Paragraph, prev: Block | undefined, next: Block | undefined, add = false, cell = false): { before: number; after: number } {
  const before = ownBefore(p, prev, add)
  return { before: add || prev?.t !== 'p' ? before : Math.max(0, before - ownAfter(prev, p, add, cell)), after: ownAfter(p, next, add, cell) }
}
