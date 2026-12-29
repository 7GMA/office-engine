/**
 * Headers and footers as a page of the view shows them: the fields only the pages know (`core/docx/page-values.ts`)
 * worked out for it. The body keeps the stored results on screen, where offsets in its text are what is edited.
 */
import { eachStyled, mapParagraphs, pageObjects, pageValue, type PageAt, type StyledPages } from '../../core/docx/page-values'
import { noteNumbers, numbered, type NoteNumbers } from '../../core/docx/note-numbers'
import type { Block, DocxMeta, SectExtra } from '../../core/docx/types'
import { pageAt, pagesOf, pieceOf, type Lines, type PageSlice } from './paginate'
import { drawnAs } from './walk'

/** the page that row of the table at block `bi` begins on; -1: it is on none yet */
function rowPage(pages: PageSlice[], bi: number, row: number): number {
  let [page, last] = pagesOf(pages, bi)
  while (page >= 0 && page < last && row >= (pieceOf(pages[page], bi).to ?? Infinity)) page++
  return page
}

/** the numbers the notes show on the pages laid out (see `noteNumbers`); pages count from 0 */
export function notesOnPages(blocks: Block[], sections: readonly { end: number; sx?: SectExtra }[], settings: DocxMeta['notePr'], pages: PageSlice[], lines: WeakMap<Block, Lines>): NoteNumbers | undefined {
  return noteNumbers(blocks, sections, settings, (_key, bi, row, p, offset) => {
    const b = blocks[bi]
    // (a reference in a text box stands where the paragraph around it does)
    const page = b.t === 'tbl' ? rowPage(pages, bi, row) : b === p ? pageAt(pages, bi, offset, lines.get(b)) : pagesOf(pages, bi)[0]
    return page < 0 ? undefined : page
  })
}

/** block `b` of the body as the page shows it: with the notes' numbers */
export const numberedBlock = (b: Block, n: NoteNumbers): Block => numbered([b], n, { copied: drawnAs })[0]

/** where the paragraphs of the styles `wanted` begin, on the pages laid out */
export function styledOnPages(blocks: Block[], wanted: ReadonlySet<string>, pages: PageSlice[]): StyledPages {
  const out: StyledPages = new Map()
  if (!wanted.size) return out
  eachStyled(blocks, wanted, (id, s, bi, row) => {
    const page = blocks[bi].t === 'tbl' ? rowPage(pages, bi, row) : pagesOf(pages, bi)[0]
    if (page < 0) return
    let list = out.get(id)
    if (!list) out.set(id, (list = []))
    list.push({ page, s })
  })
  return out
}

/**
 * A header or footer part with its page fields as `at` has them, the same list where it has none. Each is one object,
 * for the finder too (no `at`: the stored results), which so finds nothing in what another page shows otherwise.
 */
export function pageBlocks(part: Block[], at?: PageAt): Block[] {
  return mapParagraphs(part, (p, was) => {
    const now = pageObjects(p, (code) => at && pageValue(code, at))
    if (now !== was) drawnAs(now, was)
    return now
  })
}
