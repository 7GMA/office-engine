/**
 * The footnotes and endnotes after the pages: of a document's web page and its print, and below the last page of a
 * Markdown document (the pages have their references only)
 */
import { memo, type CSSProperties, type KeyboardEvent, type MouseEvent, type Ref } from 'react'
import { cssColor } from '../../core/color'
import { listPlaces } from '../../core/docx/structure'
import type { Block } from '../../core/docx/types'
import { beside } from '../../core/docx/spacing'
import { langOf, useStrings } from '../strings'
import { BlockView, frameOf, placeOf, spaceAround, type RenderCtx } from './render'
import { eachParagraph, type Notes } from './walk'

/** each note referred to in `blocks`, in the order of the references, with the mark its reference shows */
function citedIn(blocks: Block[], notes: Notes) {
  const out = new Map<string, { label: string; blocks: Block[] }>()
  eachParagraph(blocks, (p) => {
    for (const r of p.runs) {
      if (r.t !== 'ref' || !r.note) continue
      const [kind, id] = r.note
      const note = notes[kind].get(id)
      if (note && !out.has(`${kind}-${id}`)) out.set(`${kind}-${id}`, { label: r.own ?? r.text, blocks: note })
    }
  })
  return out
}

/** `back`: the color of the pages, which their text was chosen for */
export function notesList(blocks: Block[], notes: Notes, ctx: RenderCtx, docStyle: CSSProperties, back?: string) {
  const cited = citedIn(blocks, notes)
  if (!cited.size) return undefined
  return (
    <div className="de-print-notes de-doc" style={{ ...docStyle, background: cssColor(back) }}>
      <hr />
      {[...cited].map(([key, note]) => {
        const places = listPlaces(note.blocks)
        return (
          <div key={key} id={`note-${key}`} className="de-print-note">
            <a href={`#noteref-${key}`}>{note.label} ↩</a>
            <div>
              {note.blocks.map((b, i) => (
                <BlockView key={i} block={b} ctx={ctx} place={placeOf(places, b)} {...spaceAround(b, beside(note.blocks, i, -1), beside(note.blocks, i, 1), ctx.addSpace)} frame={frameOf(note.blocks, i)} />
              ))}
            </div>
          </div>
        )
      })}
    </div>
  )
}

/** what the text calls: for each note the mark it shows; a block that has not changed is not looked through again */
const marksIn = new WeakMap<Block, [id: string, mark: string][]>()

/** the footnotes `blocks` refer to, in the order of the references, as one string: what the list below shows */
export function footnotesCited(blocks: Block[]): string {
  const out = new Map<string, string>()
  for (const b of blocks) {
    let own = marksIn.get(b)
    if (!own) {
      const found: [string, string][] = []
      eachParagraph([b], (p) => {
        for (const r of p.runs) if (r.t === 'ref' && r.note?.[0] === 'foot') found.push([r.note[1], r.own ?? r.text])
      })
      marksIn.set(b, (own = found))
    }
    for (const [id, mark] of own) if (!out.has(id)) out.set(id, mark)
  }
  return out.size ? JSON.stringify([...out]) : ''
}

interface NotesBelowProps {
  root: Ref<HTMLDivElement>
  /** see `footnotesCited` */
  cited: string
  notes: Notes
  ctx: RenderCtx
  /** where it stands and how wide it is (px on screen), the sides of its text (pt) */
  top: number
  left: number
  width: number
  sides: [left: number, right: number]
  zoom: number
  docStyle: CSSProperties
  onBack: (id: string) => void
  /** a click or Enter on a link to a place in the document */
  onLink: (e: MouseEvent | KeyboardEvent) => void
}

/** the footnotes of a Markdown document, as a sheet of their own below its last page */
export const NotesBelow = memo(function NotesBelow({ root, cited, notes, ctx, top, left, width, sides, zoom, docStyle, onBack, onLink }: NotesBelowProps) {
  const str = useStrings()
  return (
    <div ref={root} className="de-footnotes" role="region" aria-label={str.docx.footnotes} style={{ top, left, width }} onClick={onLink} onKeyDown={onLink}>
      <div className="de-doc" style={{ ...docStyle, zoom, padding: `24px ${sides[1]}pt 24px ${sides[0]}pt` } as CSSProperties}>
        {(JSON.parse(cited) as [string, string][]).map(([id, mark]) => {
          const blocks = notes.foot.get(id) ?? []
          const places = listPlaces(blocks)
          return (
            <div key={id} className="de-footnote" data-footnote={id}>
              <button type="button" lang={langOf(str)} title={str.docx.backToMark(mark)} aria-label={str.docx.backToMark(mark)} onClick={() => onBack(id)}>
                {mark}
              </button>
              <div>
                {blocks.map((b, i) => (
                  <BlockView key={i} block={b} ctx={ctx} place={placeOf(places, b)} {...spaceAround(b, beside(blocks, i, -1), beside(blocks, i, 1), ctx.addSpace)} frame={frameOf(blocks, i)} />
                ))}
              </div>
            </div>
          )
        })}
      </div>
    </div>
  )
}, (a, b) => a.cited === b.cited && a.notes === b.notes && a.ctx === b.ctx && a.top === b.top && a.left === b.left && a.width === b.width && a.zoom === b.zoom && JSON.stringify([a.sides, a.docStyle]) === JSON.stringify([b.sides, b.docStyle]))
