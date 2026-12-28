/**
 * Tracked changes ("suggesting"): an edit made while tracking is turned into marks. Text taken out stays, marked
 * deleted (text the author had inserted is really removed); text put in is marked inserted. Works on the result of any
 * edit (typing, Backspace / Delete, paste, replacing a selection, several paragraphs) by comparing the paragraphs
 * before and after it, so every editing path is covered without touching them.
 *
 * Not tracked: formatting, paragraph marks (Enter, joining paragraphs), pictures and other objects (removed for real;
 * one already deleted in the file stays deleted). The reference of a note with a mark of its own is, with that mark.
 */
import type { Inline, Paragraph, TrackMark } from '../../core/docx/types'
import { goesWith } from '../../core/docx/spec'
import { findAll } from '../../core/find'
import { normalize, plen, rlen, runsText, shiftPa, splitRuns, type RRun, type Sel } from '../edit/rich'

type Tok = { b: true } | { b?: false; ch: string; run: Inline; tc?: TrackMark; obj?: boolean }

const isText = (t: Tok): t is Extract<Tok, { b?: false }> => !t.b

function flatten(paras: Paragraph[]): Tok[] {
  const out: Tok[] = []
  paras.forEach((p, i) => {
    if (i > 0) out.push({ b: true })
    for (const r of p.runs) {
      if (r.t === 'text') for (const ch of r.text.split('')) out.push({ ch, run: r, tc: r.tc })
      else out.push({ ch: '￼', run: r, obj: true, tc: r.tc })
    }
  })
  return out
}

const same = (a: Tok, b: Tok) => (a.b || b.b ? !!a.b && !!b.b : a.ch === b.ch && (!a.obj || a.run === b.run))
/** the reference of a note whose mark is the text after it: it is deleted as that text is */
const marked = (t: Tok | undefined) => !!t && isText(t) && t.run.t === 'ref' && t.run.own !== undefined
const high = (t: Tok | undefined) => !!t && isText(t) && /[\uD800-\uDBFF]/.test(t.ch)

/** global offset of a position in a list of paragraphs addressed from `pa0` (paragraph marks count one) */
function globalOf(paras: Paragraph[], pa0: string, pa: string, o: number): number | undefined {
  let g = 0
  for (let j = 0; j < paras.length; j++) {
    if (shiftPa(pa0, j) === pa) return g + o
    g += plen(paras[j].runs as RRun[]) + 1
  }
  return undefined
}

function localOf(lens: number[], pa0: string, g: number): { pa: string; o: number } {
  for (let j = 0; j < lens.length; j++) {
    if (g <= lens[j] || j === lens.length - 1) return { pa: shiftPa(pa0, j), o: Math.min(g, lens[j]) }
    g -= lens[j] + 1
  }
  return { pa: pa0, o: 0 }
}

/** rebuilds runs from tokens: characters of the same source run with the same mark join */
function runsOf(toks: Extract<Tok, { b?: false }>[]): Inline[] {
  const out: Inline[] = []
  let cur: { run: Inline; tc?: TrackMark; text: string } | null = null
  const flush = () => {
    if (!cur) return
    const { tc: _old, ...rest } = cur.run as Inline & { tc?: TrackMark }
    out.push({ ...(rest as Inline & { t: 'text' }), text: cur.text, ...(cur.tc ? { tc: cur.tc } : {}) })
    cur = null
  }
  for (const t of toks) {
    if (t.obj) {
      flush()
      out.push(t.tc === (t.run as { tc?: TrackMark }).tc ? t.run : ({ ...t.run, tc: t.tc } as Inline))
      continue
    }
    if (cur && cur.run === t.run && cur.tc === t.tc) cur.text += t.ch
    else {
      flush()
      cur = { run: t.run, tc: t.tc, text: t.ch }
    }
  }
  flush()
  return normalize(out as RRun[]) as Inline[]
}

/**
 * The edit `before` → `next` (paragraphs at `pa0`, the caret `sel` after it, `selBefore` before it) made by the author
 * of `mark`, as tracked changes.
 */
export function trackEdit(before: Paragraph[], next: Paragraph[], pa0: string, sel: Sel, selBefore: Sel | null, mark: TrackMark): { next: Paragraph[]; sel: Sel } {
  const B = flatten(before)
  const N = flatten(next)
  // the edit happened at the selection it was made on: the unchanged start / end can't reach into it
  // (else "24%" → "31%" would read as "24" → "31", the "%" matched on the wrong side)
  const ga = selBefore ? globalOf(before, pa0, selBefore.a.pa, selBefore.a.o) : undefined
  const gf = selBefore ? globalOf(before, pa0, selBefore.f.pa, selBefore.f.o) : undefined
  const maxP = ga !== undefined && gf !== undefined ? Math.min(ga, gf) : B.length
  const maxS = ga !== undefined && gf !== undefined ? B.length - Math.max(ga, gf) : B.length
  let p = 0
  while (p < maxP && p < B.length && p < N.length && same(B[p], N[p])) p++
  // (before a note's reference is before its mark too: a letter of the mark was deleted, the reference is where it was)
  if (p === maxP && marked(B[p]) && p < N.length && same(B[p], N[p])) p++
  if (high(B[p - 1])) p--
  let s = 0
  while (s < maxS && s < B.length - p && s < N.length - p && same(B[B.length - 1 - s], N[N.length - 1 - s])) s++
  if (s > 0 && /[\uDC00-\uDFFF]/.test((B[B.length - s] as { ch?: string }).ch ?? '')) s--
  const removed = B.slice(p, B.length - s)
  const inserted = N.slice(p, N.length - s)
  if (!removed.some(isText) && !inserted.some(isText)) return { next, sel }

  // A change right next to one of the same kind by the same author, made since the document was opened, goes on with
  // it, under its mark: letters typed one after another are one insertion of when it began, as in Word. (Every edit
  // comes with a mark of its own time, and runs join only under the same mark: a word typed across the end of a second
  // was two insertions.) A change read from the file has its w:id: it was made before, and what is typed now is a
  // change of its own, of now, also when the author's name is the same (two people who never set one are both "Me").
  const own = (t: Tok | undefined, k: TrackMark['k']): TrackMark | undefined => {
    if (!t || !isText(t) || (t.obj && !marked(t)) || !t.tc || t.tc.k !== k || t.tc.author !== mark.author || t.tc.mv || t.tc.id !== undefined) return undefined
    // (a deletion of text someone inserted carries that insertion: it belongs to that text, not to the change)
    const { ins: theirs, ...plain } = t.tc
    return theirs ? plain : t.tc
  }
  const left = p > 0 ? B[p - 1] : undefined
  const right = s > 0 ? B[B.length - s] : undefined

  // what stays of the removed text: deleted marks. The author's own insertion taken out again is gone for good;
  // someone else's becomes a deletion, so the reviewer still sees it. Objects go for real, unless already deleted.
  // (an object the edit puts back as it was, a deleted one a selection goes over, is not taken out: it would be twice)
  const back = new Set(inserted.flatMap((t) => (isText(t) && t.obj ? [t.run] : [])))
  const stays = removed.filter((t): t is Extract<Tok, { b?: false }> => isText(t) && !(t.obj && back.has(t.run)) && (t.tc?.k === 'del' || ((!t.obj || marked(t)) && !(t.tc?.k === 'ins' && t.tc.author === mark.author))))
  const struck = (t: Tok | undefined) => !!t && isText(t) && t.tc?.k !== 'del'
  const text = (t: Tok) => isText(t) && !t.obj
  // In the paragraph, the text before the edit is followed by what stays (deletions made before, and the text struck
  // out now), then by the new text, then by the text after the edit. A change goes on with the one beside it only when
  // all of it touches that one: the text struck out is of one piece (no deletion made before in it), the new text is
  // text only (a paragraph mark or an object splits it), and nothing else is between them.
  let first = -1
  let last = -1
  stays.forEach((t, i) => {
    if (!struck(t)) return
    if (first < 0) first = i
    last = i
  })
  // (a note's reference struck out with the last letter of its mark: it goes on with the letters struck out before)
  if (first >= 0 && first < last && marked(stays[first]) && !struck(stays[first + 1])) first = stays.findIndex((t, i) => i > first && struck(t))
  const piece = first >= 0 && stays.slice(first, last + 1).every(struck)
  const del: TrackMark =
    (piece ? own(first > 0 ? stays[first - 1] : left, 'del') ?? own(last < stays.length - 1 ? stays[last + 1] : inserted.length ? undefined : right, 'del') : undefined) ??
    { ...mark, k: 'del' }
  const kept = stays.map((t) => (struck(t) ? { ...t, tc: t.tc?.k === 'ins' ? { ...del, ins: t.tc } : del } : t))
  const ins: TrackMark =
    (inserted.length && inserted.every(text) ? own(stays.length ? stays[stays.length - 1] : left, 'ins') ?? own(right, 'ins') : undefined) ?? { ...mark, k: 'ins' }

  // the paragraphs of `next`, the kept text put back where the removal was, the new text marked
  const paras: Extract<Tok, { b?: false }>[][] = [[]]
  N.forEach((t, i) => {
    if (i === p) paras[paras.length - 1].push(...kept)
    if (!isText(t)) {
      paras.push([])
      return
    }
    paras[paras.length - 1].push(i >= p && i < N.length - s && !t.obj ? { ...t, tc: ins } : t)
  })
  if (p >= N.length) paras[paras.length - 1].push(...kept)
  const out = next.map((q, j) => ({ ...q, runs: runsOf(paras[j] ?? []), edited: true }))

  // the caret: after the kept text when it was past the removal (typing over a selection, Delete), else where it was
  // (a note's reference and its mark are one place: Delete before the two, or in the mark, is at the start as well)
  const fwd =
    !!selBefore &&
    selBefore.a.pa === selBefore.f.pa &&
    selBefore.a.o === selBefore.f.o &&
    (ga === p || (ga !== undefined && ga < B.length - s && (marked(B[p]) || (ga === p - 1 && marked(B[ga])))))
  const lens = out.map((q) => plen(q.runs as RRun[]))
  const move = (pos: Sel['a']) => {
    const g = globalOf(next, pa0, pos.pa, pos.o)
    if (g === undefined) return pos
    return localOf(lens, pa0, g > p || (g === p && fwd) ? g + kept.length : g)
  }
  return { next: out, sel: { a: move(sel.a), f: move(sel.f) } }
}

/** runs [a, b) with their changes accepted (inserted text stays, deleted text goes) or rejected (the other way round) */
export function resolveRuns(runs: Inline[], a: number, b: number, accept: boolean): Inline[] {
  const [l, rest] = splitRuns(runs as RRun[], a)
  const [mid, r] = splitRuns(rest, b - a)
  const kept = (mid as Inline[]).flatMap((x) => {
    // (the changes of a field's other runs go with it: it is written anew, see `Inline.other`)
    const { tc, other, sides, ...plain } = x as Inline & { other?: TrackMark; sides?: [string, string] }
    if (!tc && !other) return [x]
    // (and what is left of its result is what that side had)
    return tc && goesWith(tc, accept) ? [] : [{ ...plain, ...(sides ? { result: sides[accept ? 0 : 1] } : {}) } as Inline]
  })
  return normalize([...l, ...kept, ...r] as RRun[]) as Inline[]
}

/**
 * The page breaks between `paras` (parts of one paragraph, one after the other) accepted or rejected: one that goes
 * joins the parts beside it, one that stays loses its mark.
 */
export function resolveBreaks(paras: Paragraph[], accept: boolean): Paragraph[] {
  const out: Paragraph[] = []
  for (const p of paras) {
    const tc = p.br?.tc
    const last = out[out.length - 1]
    if (!tc || !last || last.pid !== p.pid) out.push(p)
    else if (goesWith(tc, accept)) out[out.length - 1] = { ...last, runs: normalize([...last.runs, ...p.runs] as RRun[]) as Inline[], edited: true }
    else {
      const { tc: _tc, ...br } = p.br!
      out.push({ ...p, br, edited: true })
    }
  }
  return out
}

/**
 * [start, end) of the places in `runs` that read `q` without the text marked as deleted, at most `max` of them. One may
 * go across such text, which is then inside its range.
 */
export function findLive(runs: Inline[], q: string, max: number): [number, number][] {
  const live = runs.filter((r) => r.tc?.k !== 'del')
  const found = findAll(runsText(live as RRun[]), q, max)
  if (live.length === runs.length || !found.length) return found
  /** where the pieces of that text start in it, and in the paragraph */
  const pieces: [number, number][] = []
  let [n, o] = [0, 0]
  for (const r of runs) {
    if (r.tc?.k !== 'del') {
      pieces.push([n, o])
      n += rlen(r as RRun)
    }
    o += rlen(r as RRun)
  }
  // (asked for from left to right)
  let k = 0
  const at = (i: number) => {
    while (k + 1 < pieces.length && pieces[k + 1][0] <= i) k++
    return pieces[k][1] + i - pieces[k][0]
  }
  return found.map(([a, b]) => [at(a), at(b - 1) + 1])
}

export const hasChanges = (p: Paragraph) => !!p.br?.tc || p.runs.some((r) => !!markOf(r))

/** the change a run is shown to have: its own, else that of a field's other runs */
const markOf = (r: Inline): TrackMark | undefined => r.tc ?? (r.t === 'field' ? r.other : undefined)

/**
 * [start, end) of each run of tracked change in a paragraph. `brk`: the page break before this part of it, a change of
 * its own at the start (no characters: the caret stands on it).
 */
export function changeSpans(p: Paragraph): { a: number; b: number; tc: TrackMark; brk?: true }[] {
  const out: { a: number; b: number; tc: TrackMark; brk?: true }[] = p.br?.tc ? [{ a: 0, b: 0, tc: p.br.tc, brk: true }] : []
  let o = 0
  for (const r of p.runs) {
    const n = r.t === 'text' ? r.text.length : 1
    const tc = markOf(r)
    if (tc) {
      const last = out[out.length - 1]
      if (last && !last.brk && last.b === o && last.tc.k === tc.k && last.tc.author === tc.author) last.b = o + n
      else out.push({ a: o, b: o + n, tc })
    }
    o += n
  }
  return out
}
