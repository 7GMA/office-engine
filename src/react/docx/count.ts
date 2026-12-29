import type { Block } from '../../core/docx/types'
import { isHidden } from '../../core/docx/table-look'
import { shownText } from './anchors'

/** Word counts CJK ideographs and kana as one word each; the rest is split on whitespace. */
const CJK = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u
const WS = /\s/u
const WORD = /[\p{L}\p{N}]/u

export function countWords(text: string): number {
  let n = 0
  let letters = false
  for (const ch of text) {
    if (CJK.test(ch)) {
      if (letters) n++
      n++
      letters = false
    } else if (WS.test(ch)) {
      if (letters) n++
      letters = false
    } else if (WORD.test(ch)) {
      letters = true
    }
  }
  return n + (letters ? 1 : 0)
}

/**
 * The words of a document's body, its tables' too. What each paragraph has is kept in `known` (a paragraph that changes
 * is another object), so that counting again while someone types does not read the document again.
 */
export function countBlocks(blocks: Block[], known: WeakMap<Block, number>): number {
  let n = 0
  for (const b of blocks) {
    let w = known.get(b)
    if (w === undefined) {
      w = 0
      if (b.t === 'p') w = countWords(shownText(b))
      else if (b.t === 'tbl') for (const r of b.rows) if (!isHidden(r)) for (const c of r.cells) w += countBlocks(c.blocks, known)
      known.set(b, w)
    }
    n += w
  }
  return n
}
