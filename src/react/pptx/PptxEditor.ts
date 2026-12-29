import { cssFont } from '../../core/fonts'
import { listCounter } from '../../core/pptx/numbering'
import type { TextSize } from '../../core/pptx/fit'
import { frameOfText, heightFor, type Framed } from '../../core/pptx/textframe'
import type { PParaSpec, PRunSet, RunLook, SlideModel, TextBody, TPara, TRun } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { getSel, holdsParas, lookTyped, opDelete, opInsertRuns, ordered, RichInput, type ReplaceOpts, type RichHost } from '../edit/input'
import { stepSize } from '../edit/format-values'
import { collapsed, formatted, linkOf as linked, mapRange, normalize, plen, runAt, sliceRuns, splitRuns, type RRun, type Sel } from '../edit/rich'

/** clipboard type of a selection with fields or equations (see `copy`) */
const CLIP = 'application/x-office-engine-slide-text'

type RunStyle = Omit<TRun, 'text' | 'br' | 'fld' | 'src' | 'href' | 'rp'>
/** a format given to text: how it looks here (sizes as drawn), and what is written (as the file counts them) */
interface Patch {
  s: Partial<RunStyle>
  d: PRunSet
}
/** nothing set: what takes the place of all that was set on a run before its formatting was cleared */
const UNSET: PRunSet = { b: undefined, i: undefined, u: undefined, strike: undefined, sz: undefined, color: undefined, font: undefined, hl: undefined, baseline: undefined }
/**
 * A run with how its characters were read back (`view.read`), the style and the settings it had then (`of`, `set`) and
 * the level its paragraph was read at: for drawing, and for the size the toolbar says.
 */
type ERun = RRun & { view?: { of: RunStyle; set: RRun['d']; read: RunStyle; lvl: number } }

export interface EPara {
  runs: RRun[]
  base: TPara
  algn: TPara['algn']
  algnSet?: boolean
  /** paragraph changes made here (written back) */
  pp?: { lvl?: number; bullet?: 'none' | 'bullet' | 'number'; lnPct?: number }
  /**
   * The paragraph as the slide was read after it was written, and the `pp` that was written. Only the drawing reads it
   * (`toTPara`): what the keys do and what is written go by `base`, `pp` and the runs' `s`, as before any write.
   */
  look?: { para: TPara; pp?: EPara['pp'] }
  k?: number
  caret?: RRun
  /** counts up when the paragraph is to be drawn anew (see `ReplaceOpts.remount`) */
  ver?: number
}

interface Entry {
  before: EPara[]
  after: EPara[]
  selBefore: Sel
  selAfter: Sel
  /** `selBefore` was that of a select-all */
  whole?: boolean
  label: string
  t: number
}

export interface PptxFormat {
  b: boolean
  i: boolean
  u: boolean
  strike: boolean
  sz?: number
  color?: string
  font?: string
  algn?: string
  hl?: string
  baseline?: number
  bullet?: 'none' | 'bullet' | 'number'
  lvl: number
  lnPct?: number
}

const styleOf = (r: RunLook | TRun): RunStyle => ({ sz: r.sz, b: r.b, i: r.i, u: r.u, strike: r.strike, color: r.color, font: r.font, baseline: r.baseline, caps: r.caps, smallCaps: r.smallCaps, uStyle: r.uStyle, spc: r.spc, sym: r.sym, symText: r.symText, math: 'math' in r ? r.math : undefined, hl: r.hl, line: r.line, hollow: r.hollow, grad: r.grad, uColor: r.uColor })

/** what takes a format: text, and a field. An equation stays as it is */
const formats = (r: RRun) => r.t === 'text' || (r.t === 'fld' && !(r.s as RunStyle | undefined)?.math)

/**
 * What a paragraph that loses all its text remembers of it, for what is typed there next and for the mark at its end:
 * the look of the first run that had one, and where that is from
 */
function markOf(runs: RRun[]): RRun | undefined {
  const r = runs.find(formats)
  return r && { ...r, t: 'text', text: '' }
}

/** what the link of a run is to the editor (`lk`): text typed after it is not in it. The run of the file keeps the link itself */
const linkOf = (r: TRun): { lk?: string } => {
  const to = r.show ?? r.jump ?? r.href
  return to === undefined ? {} : { lk: `${r.show ? 'show' : r.jump !== undefined ? 'slide' : 'url'}:${to}` }
}

/** the link of each run. A line break and an equation have none in the file: between two runs of one link they are in that link */
function linksOf(runs: TRun[]): { lk?: string }[] {
  const out = runs.map(linkOf)
  let from = -1
  runs.forEach((r, i) => {
    if (r.br || (r.fld && out[i].lk === undefined)) return
    if (from >= 0 && out[from].lk !== undefined && out[from].lk === out[i].lk) for (let k = from + 1; k < i; k++) out[k] = out[i]
    from = i
  })
  return out
}

function toEdit(p: TPara): EPara {
  const links = linksOf(p.runs)
  // (`rp`: runs that differ in the file, in anything, are not joined: a joined run is written as its first)
  const runs: RRun[] = p.runs.map((r, i) =>
    r.fld ? { t: 'fld', text: r.text, s: styleOf(r), src: r.src, ...links[i] } : { t: 'text', text: r.br ? '\n' : r.text, s: styleOf(r), src: r.src, ...(r.rp ? { rp: r.rp } : {}), ...links[i] },
  )
  return { runs: normalize(runs), base: p, algn: p.algn, k: p.k }
}

const bulletOf = (p: EPara) => p.pp?.bullet ?? p.base.buKind ?? 'none'
const lvlOf = (p: EPara) => p.pp?.lvl ?? p.base.lvl ?? 0

/** whether what was read back at level `lvl` still says how paragraph `p` looks: a level gives sizes and margins */
const holds = (p: EPara, lvl: number) => lvlOf(p) === lvl

/** what a paragraph is drawn from */
function drawn(p: EPara): { base: TPara; seen: EPara['pp'] } {
  // (a level or a kind of list changed since the slide was read is drawn from the paragraph as the edit began, as one
  // never written is: what was read in between says nothing of the new one)
  const { look } = p
  return look && holds(p, look.para.lvl ?? 0) && p.pp?.bullet === look.pp?.bullet ? { base: look.para, seen: look.pp } : { base: p.base, seen: undefined }
}

/** the style a run of paragraph `p` is drawn in: the one read back, under what was set on the run since */
function drawnStyle(p: EPara, r: ERun): RunStyle {
  const own = (r.s ?? {}) as RunStyle
  if (!r.view || !holds(p, r.view.lvl)) return own
  const { of, set, read } = r.view
  // (a setting counts also when it is what the run's style already said: 32 pt set on text that is drawn at 18)
  const d = r.d as Record<string, unknown> | undefined
  const since = (Object.keys({ ...of, ...own, ...d }) as (keyof RunStyle)[]).filter((k) => own[k] !== of[k] || d?.[k] !== (set as typeof d)?.[k])
  return { ...read, ...Object.fromEntries(since.map((k) => [k, own[k]])) } as RunStyle
}

/** the selection of the edited text `root` as HTML: the elements drawn, without the attributes of the viewer */
function drawnHtml(root: HTMLElement): string {
  const sel = getSel(root)
  if (!sel?.rangeCount) return ''
  const picked = sel.getRangeAt(0)
  const doc = root.ownerDocument
  const out = doc.createElement('div')
  for (const p of root.querySelectorAll('[data-pa]')) {
    if (!picked.intersectsNode(p)) continue
    const line = p.cloneNode(false) as HTMLElement
    for (const span of p.querySelectorAll(':scope > [data-o]')) {
      const part = doc.createRange()
      part.selectNodeContents(span)
      if (picked.compareBoundaryPoints(Range.START_TO_START, part) > 0) part.setStart(picked.startContainer, picked.startOffset)
      if (picked.compareBoundaryPoints(Range.END_TO_END, part) < 0) part.setEnd(picked.endContainer, picked.endOffset)
      if (part.collapsed) continue
      const piece = span.cloneNode(false)
      piece.appendChild(part.cloneContents())
      line.appendChild(piece)
    }
    // (tabs and runs of spaces stay)
    line.style.whiteSpace = 'pre-wrap'
    out.appendChild(line)
  }
  for (const el of out.querySelectorAll('*')) {
    // (the gap of a laid tab means nothing elsewhere)
    if (el.classList.contains('de-tabchar')) el.removeAttribute('style')
    for (const { name } of Array.from(el.attributes)) if (name.startsWith('data-') || name === 'class' || name === 'contenteditable') el.removeAttribute(name)
  }
  return out.innerHTML
}

/** (a line break is no text: no number and no bullet for it) */
const hasText = (p: EPara) => p.runs.some((r) => r.t === 'fld' || !!r.text?.replace(/\n/g, ''))

/** the list numbering a paragraph is drawn with: that of the slide, unless the list is being turned into another kind */
function autoOf(p: EPara): TPara['auto'] {
  const { base, seen } = drawn(p)
  if (p.pp?.bullet === seen?.bullet) return base.auto
  // (what `applyPPr` writes for a numbered list)
  return p.pp?.bullet === 'number' ? { type: 'arabicPeriod', startAt: 1 } : undefined
}

/** `num`: the number of an auto-numbered paragraph, counted among the paragraphs as they are now */
export function toTPara(p: EPara, num?: string): TPara {
  const { base, seen } = drawn(p)
  const lvl = lvlOf(p)
  const first = p.runs.find((r) => r.t === 'text')
  // (of a paragraph left without text: the look of what it had is that of its end)
  const left = !p.runs.length && p.caret ? drawnStyle(p, p.caret) : undefined
  const sz = (first && drawnStyle(p, first).sz) ?? left?.sz ?? base.endSz
  // approximate the look of edited bullets / levels until the slide is read again (see `adopt`)
  const relisted = p.pp?.bullet !== seen?.bullet
  const look = base.bullet ?? (hasText(p) ? base.emptyBullet : undefined)
  let bullet = !relisted ? look : p.pp?.bullet === 'none' ? undefined : { text: '•', sz, color: look?.color }
  if (num !== undefined && bullet) bullet = { ...bullet, text: num }
  const shift = (lvl - (base.lvl ?? 0)) * 48
  const hang = relisted && p.pp?.bullet !== 'none' && !look ? 27 : 0
  // (a list switched off: all lines start at the level's place, see `applyPPr`)
  const off = relisted && p.pp?.bullet === 'none'
  return {
    ...base,
    ...(left ? { endSz: sz, end: left } : {}),
    ver: p.ver,
    bullet,
    marL: off ? lvl * 48 : Math.max(0, base.marL + shift + hang),
    indent: off ? 0 : hang ? -hang : base.indent,
    lnPct: p.pp?.lnPct !== seen?.lnPct ? p.pp?.lnPct : base.lnPct,
    algn: p.algnSet ? p.algn : base.algn,
    runs: p.runs.map((r) => (r.t === 'fld' ? { ...drawnStyle(p, r), text: r.text ?? '', fld: true } : { ...drawnStyle(p, r), text: r.text ?? '' })) as TRun[],
  }
}

/** the text body of shape `sid` (of its table cell `cell`) in a slide as read */
function textOf(model: SlideModel, sid: number, cell?: [number, number]): TextBody | undefined {
  for (const e of model.els) {
    if (cell && e.t === 'table' && e.sid === sid) return e.rows[cell[0]]?.cells[cell[1]]?.text
    if (!cell && e.t === 'shape' && e.sid === sid) return e.text
  }
  return undefined
}

/** the paragraphs as they are written */
const specsOf = (paras: EPara[]): PParaSpec[] =>
  paras.map((p) => ({
    k: p.k,
    algn: p.algnSet ? p.algn : undefined,
    ...p.pp,
    runs: p.runs.map((r) =>
      r.t === 'fld' ? { text: '', src: r.src as [number, number], fld: true, set: r.d as PRunSet | undefined } : { text: r.text ?? '', src: r.src as [number, number] | undefined, set: r.d as PRunSet | undefined },
    ),
    ...(!p.runs.length && p.caret ? { end: { src: p.caret.src as [number, number] | undefined, set: p.caret.d as PRunSet | undefined } } : {}),
  }))

/** what a text says and how, without what only says where that stands in the file */
const said = (body: TextBody) => JSON.stringify(body.paras.map(({ k, ver, runs, ...p }) => [p, runs.map(({ src, ...r }) => r)]))

/** the characters of the paragraphs, a field as one, with a line break between two */
const flat = (paras: EPara[]) => paras.map((p) => p.runs.map((r) => (r.t === 'fld' ? '\uFFFC' : (r.text ?? ''))).join('')).join('\n')

/**
 * Where the point `at` of the paragraphs `was` is in the paragraphs `now`: before what differs, it stays; after it, it
 * stays as far from the end; in it, it goes to its end.
 */
function movedPoint(at: Sel['a'], was: EPara[], now: EPara[]): Sel['a'] {
  const a = flat(was)
  const b = flat(now)
  const before = was.slice(0, Number(at.pa))
  const off = before.reduce((n, p) => n + plen(p.runs) + 1, 0) + at.o
  const most = Math.min(a.length, b.length)
  let head = 0
  while (head < most && a[head] === b[head]) head++
  let tail = 0
  while (tail < most - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++
  let to = off <= head ? off : off >= a.length - tail ? off + b.length - a.length : b.length - tail
  let pa = 0
  while (pa < now.length - 1 && to > plen(now[pa].runs)) to -= plen(now[pa++].runs) + 1
  return { pa: String(pa), o: Math.max(0, Math.min(to, plen(now[pa].runs))) }
}

/**
 * The runs of an edited paragraph, each told how its characters look in the paragraph read back (`read`): the size a
 * level gives, say. Its own style is left as it is. All as they were when the two do not hold the same number of
 * characters.
 */
function viewed(runs: RRun[], read: TRun[], lvl: number): RRun[] {
  const len = (r: TRun) => (r.fld || r.br ? 1 : r.text.length)
  if (plen(runs) !== read.reduce((n, r) => n + len(r), 0)) return runs
  let o = 0
  return runs.map((r): ERun => {
    const from = o
    o += plen([r])
    const of = (r.s ?? {}) as RunStyle
    let at = 0
    let br: TRun | undefined
    for (const x of read) {
      const end = at + len(x)
      if (end > from && at < o) {
        // (a line break has a size and nothing else)
        if (!x.br) return { ...r, view: { of, set: r.d, read: styleOf(x), lvl } }
        br ??= x
      }
      at = end
    }
    return br ? { ...r, view: { of, set: r.d, read: { ...of, sz: br.sz }, lvl } } : r
  })
}

/** an edit of a text on its way to the presentation */
interface Write {
  slide: number
  /** the slide's part: its number can change before this is written */
  part?: string
  sid: number
  cell?: [number, number]
  paras: EPara[]
  specs: PParaSpec[]
  size?: TextSize
  failed?: number
  step: boolean
}
/** something to do to the presentation after the edits before it, and before those after it */
interface Run {
  run: () => unknown
}

/** Text editing of one shape on one slide. */
/** times an edit the worker refused is sent again (at the next commit or save) before it is given up */
const MAX_COMMIT_TRIES = 3

export class PptxEditor implements RichHost<EPara> {
  readonly input: RichInput
  paras: EPara[] = []
  body?: TextBody
  slide = -1
  sid = -1
  /** [row, column] when the text is a table cell's (`sid` is then the table's id) */
  cell?: [number, number]
  pendingSel: Sel | null = null
  pendingNoRefocus = false
  private history: Entry[] = []
  private future: Entry[] = []
  private pend: (Patch & { at: { pa: string; o: number } }) | null = null
  private timer: ReturnType<typeof setTimeout> | undefined
  private changedSinceCommit = false
  private commits: (Write | Run)[] = []
  /** the next edit written begins an undo step of its own: the text was just entered */
  private step = true
  /** the text as the edit began, and the size of its box: undone to it, the box is that size again */
  private first?: { paras: EPara[]; size?: TextSize }
  /** says of clipboard data that it was copied from the text now edited */
  private clip = ''
  private committing?: Promise<void>
  /** when the text was entered, as a room tells it (see `pptx.stamp`): asked then, given back with what is said of it since */
  private stamp: Promise<number> = Promise.resolve(0)
  onChange?: () => void
  onCommitted?: (slide: number, model: SlideModel) => void
  onDirty?: () => void
  /** Undo (or Redo) with nothing typed here to take back (or bring back): the presentation's own history is next */
  onPast?: (redo: boolean) => void
  /** all that was typed is in the presentation (see `onDirty`: typed, and written a moment later) */
  onWritten?: () => void
  onState?: (s: PptxFormat | null) => void
  /** Tab / Shift+Tab in a table cell: go to the next / previous cell */
  onCellMove?: (d: 1 | -1) => void
  /** the shape of the text as its slide is read now: its size and outline say where the text stands */
  shape?: (slide: number, sid: number) => Framed | undefined
  private stateSubs = new Set<(s: PptxFormat | null) => void>()
  /** hears the current formatting state, then every one `onState` does (the viewer's controller, beside the toolbar) */
  subscribeState(fn: (s: PptxFormat | null) => void): () => void {
    this.stateSubs.add(fn)
    fn(this.state())
    return () => {
      this.stateSubs.delete(fn)
    }
  }
  private emitState(s: PptxFormat | null) {
    this.onState?.(s)
    for (const fn of this.stateSubs) fn(s)
  }

  constructor(private client: DocumentClient) {
    this.input = new RichInput(this)
  }

  get active() {
    return this.sid >= 0
  }

  /** the text as the presentation was last known to have it (see `incoming`) */
  /** the part of the slide of the text: it stays its slide while the number changes */
  part?: string
  private known = ''
  /** the paragraphs as last read, or sent to be written: a write of the same says nothing, and takes out what others wrote */
  private written = ''
  /** the slide of the text as last heard of, and whether the box is still to take its text (`incoming`) */
  private latest?: SlideModel
  private waiting = false

  begin(slide: number, sid: number, body: TextBody, cell?: [number, number], box?: TextSize) {
    this.end()
    this.slide = slide
    this.part = this.client.info?.pptx?.slides[slide]?.path
    this.sid = sid
    this.cell = cell
    this.take(body)
    this.first = { paras: this.paras, size: box && { w: box.w, h: box.h, box: true } }
    this.history = []
    this.future = []
    this.pend = null
    this.step = true
    this.clip = Math.random().toString(36).slice(2)
    this.stamp = Promise.resolve(this.client.call('pptx.stamp')).catch(() => 0)
  }

  private take(body: TextBody) {
    this.body = body
    this.known = said(body)
    this.paras = (body.paras.length ? body.paras : [{ algn: 'left', marL: 0, indent: 0, spcBef: 0, spcAft: 0, runs: [], endSz: 18 } as TPara]).map(toEdit)
    this.written = JSON.stringify(specsOf(this.paras))
    this.waiting = false
  }

  /**
   * The slide of the text being edited was changed by others, and is now `model`. The box takes the text as it is now,
   * the caret staying by what it was by: left with what it began with, its next write would take their text out again.
   * What was typed here before is in the presentation; Undo inside the text goes on there, as after `apart`. Not while
   * something typed here is still on its way or an input method is composing: the box takes it when that is over. What
   * is written meanwhile is this box's paragraphs as a whole, over theirs (the last writer wins, nothing is merged).
   */
  incoming(model: SlideModel) {
    if (this.sid < 0) return
    this.latest = model
    this.waiting = this.unwritten || this.input.isComposing
    if (this.waiting) return
    const body = textOf(model, this.sid, this.cell)
    if (!body || said(body) === this.known) return
    const was = this.paras
    // (one not yet drawn from the last time it was taken: the page still shows the paragraphs before those)
    const sel = this.pendingSel ?? this.input.sel() ?? this.input.lastSel
    const ver = Math.max(0, ...was.map((p) => p.ver ?? 0)) + 1
    this.take(body)
    this.paras = this.paras.map((p) => ({ ...p, ver }))
    this.first = undefined
    this.history = []
    this.future = []
    this.step = true
    this.stamp = Promise.resolve(this.client.call('pptx.stamp')).catch(() => 0)
    if (sel) {
      const to = { a: movedPoint(sel.a, was, this.paras), f: movedPoint(sel.f, was, this.paras) }
      if (this.pend) this.pend = { ...this.pend, at: movedPoint(this.pend.at, was, this.paras) }
      this.pendingSel = this.input.lastSel = to
      this.pendingNoRefocus = true
    }
    this.onChange?.()
    this.emitState(this.state())
  }

  /** an input method is done: what was to be taken after it can be */
  composed() {
    this.retake()
  }

  private retake() {
    if (this.waiting && this.latest) this.incoming(this.latest)
  }

  /** how many steps of the presentation's history are behind the text being edited: none of its own among them */
  async behind(): Promise<number> {
    return this.client.call('pptx.entered', await this.stamp)
  }

  /** the slide list changed under the text (a collaborator's edit): it goes on in its slide, now the one at `slide` */
  moveSlide(slide: number) {
    this.slide = slide
    // the slides are drawn again: the caret returns to where it was
    this.pendingSel = this.input.lastSel ?? this.pendingSel
  }

  end() {
    clearTimeout(this.timer)
    if (this.sid >= 0) {
      if (this.changedSinceCommit) this.commitInBackground()
      if (this.forgetUndone()) this.commitInBackground()
    }
    this.input.detach()
    this.input.clearSelection()
    this.sid = -1
    this.slide = -1
    this.cell = undefined
    this.body = undefined
    this.emitState(null)
  }

  text(): TextBody | undefined {
    if (!this.body) return undefined
    const count = listCounter()
    const paras = this.paras.map((p) => {
      const { base, seen } = drawn(p)
      const plain = (p.pp?.bullet !== seen?.bullet ? p.pp?.bullet : (base.buKind ?? 'none')) === 'none'
      return toTPara(p, count({ lvl: lvlOf(p), auto: autoOf(p), plain, text: hasText(p) }))
    })
    return { ...this.body, empty: false, paras }
  }

  /** whether something typed since the text was entered (or since `apart`) is in the presentation or on its way */
  get wrote() {
    return this.sid >= 0 && !this.step
  }
  /** whether Undo has something of the text typed here to take back */
  get typed() {
    return this.history.length > 0
  }

  /** all that was typed is undone again: what was written of it is no edit, and leaves the presentation's history */
  private forgetUndone(): boolean {
    if (this.step || this.history.length) return false
    const slide = this.slide
    const stamp = this.stamp
    this.commits.push({
      run: async () => {
        const r = await this.client.call('pptx.forget', await stamp)
        if (r) this.onCommitted?.(r.index ?? slide, r.model)
      },
    })
    this.step = true
    return true
  }

  /**
   * Does `run` (a change to the presentation made beside the text being edited, as to the box's alignment) as a step of
   * its own in the one history: what was typed before it is written first and taken back after it, what is typed next
   * begins a new step, and Undo inside the text goes to the presentation's history from here on.
   */
  apart(run: () => unknown) {
    if (this.changedSinceCommit) this.commitInBackground()
    this.forgetUndone()
    this.history = []
    this.future = []
    this.step = true
    this.commits.push({ run })
    this.commitInBackground()
  }

  // ---------------------------------------------------------------- RichHost

  para(pa: string) {
    return this.paras[Number(pa)]
  }
  span(a: string, b: string) {
    const out: string[] = []
    for (let i = Number(a); i <= Number(b); i++) out.push(String(i))
    return out
  }
  prev(pa: string) {
    return Number(pa) > 0 ? String(Number(pa) - 1) : undefined
  }
  next(pa: string) {
    return Number(pa) < this.paras.length - 1 ? String(Number(pa) + 1) : undefined
  }
  cmp(a: string, b: string) {
    return Number(a) - Number(b)
  }
  allSelected() {
    return this.input.selectingAll
  }
  withRuns(p: EPara, runs: RRun[]): EPara {
    return runs.length ? { ...p, runs } : { ...p, runs, caret: markOf(p.runs) ?? p.caret }
  }
  split(p: EPara, left: RRun[], right: RRun[]): [EPara, EPara] {
    return [
      // (Enter at the start of a paragraph: the empty line above keeps the look of the text)
      { ...p, runs: left, ...(!left.length && right.length ? { caret: markOf(right) } : {}) },
      { ...p, runs: right, caret: right.length ? undefined : runAt(left, plen(left)) ?? p.caret },
    ]
  }
  join(a: EPara, b: EPara, runs: RRun[]): EPara {
    return runs.length ? { ...a, runs } : { ...a, runs, caret: markOf(a.runs) ?? a.caret ?? markOf(b.runs) ?? b.caret }
  }
  /** the run text takes its look from where the paragraph has no text to say */
  private mark(p: EPara): RRun {
    return p.caret ?? { t: 'text', text: '', s: styleOf(drawn(p).base.end ?? { sz: p.base.endSz }) }
  }
  defaultRun(p: EPara): Partial<RRun> | undefined {
    const last = [...p.runs].reverse().find((r) => r.t === 'text')
    return { ...(last ?? this.mark(p)), text: '' }
  }
  pendingStyle() {
    return this.pend ? ({ s: this.pend.s, d: this.pend.d } as Partial<RRun>) : undefined
  }
  clearPending() {
    this.pend = null
  }
  styleKey(p: EPara): string {
    return String(lvlOf(p))
  }

  /**
   * A selection with a field, an equation or a symbol font's characters in it is put on the clipboard as the model's
   * text (the page shows other characters for those of a symbol font), and with those runs as they are for pasting into
   * the same text; any other is left to the browser.
   */
  copy(sel: Sel, data: DataTransfer, cut: boolean): boolean {
    const [a, b] = ordered(this, sel)
    const first = Number(a.pa)
    const lines = this.paras.slice(first, Number(b.pa) + 1).map((p, i) => sliceRuns(p.runs, i ? 0 : a.o, first + i === Number(b.pa) ? b.o : plen(p.runs)))
    const sym = (r: RRun) => !!(r.s as RunStyle | undefined)?.sym
    const whole = (r: RRun) => r.t === 'fld' || sym(r)
    if (!lines.some((runs) => runs.some(whole))) return false
    // (for other programs, what the browser would have put there for a symbol font's text: the drawn characters with
    // their look. A field or an equation goes as text alone, so that a document goes on taking its text)
    if (lines.some((runs) => runs.some(sym)) && !lines.some((runs) => runs.some((r) => r.t === 'fld')) && this.input.root) data.setData('text/html', drawnHtml(this.input.root))
    data.setData('text/plain', lines.map((runs) => runs.map((r) => r.text ?? '').join('')).join('\n'))
    // (other text takes the look of where it is pasted, as pasted text does)
    data.setData(CLIP, JSON.stringify({ of: this.clip, lines: lines.map((runs) => runs.map((r) => (whole(r) ? r : { t: 'text', text: r.text }))) }))
    if (cut) opDelete(this, sel)
    return true
  }

  pasteRich(sel: Sel, data: DataTransfer): boolean {
    const clip = data.getData(CLIP)
    const read = clip ? (JSON.parse(clip) as { of: string; lines: RRun[][] }) : undefined
    // (a field or an equation is told by where it is in this text: another has none of it, and gets the text)
    if (read?.of !== this.clip) return false
    opInsertRuns(this, sel, read.lines)
    return true
  }

  replace(pas: string[], next: EPara[], sel: Sel, opts: ReplaceOpts & { history?: boolean } = {}) {
    const before = this.paras
    const i0 = Number(pas[0])
    // (an input method wrote into the elements itself: React is given new ones, as in a document)
    if (opts.remount) next = next.map((p) => ({ ...p, ver: (p.ver ?? 0) + 1 }))
    this.paras = [...before.slice(0, i0), ...next, ...before.slice(i0 + pas.length)]
    if (opts.history !== false) {
      const now = Date.now()
      const last = this.history[this.history.length - 1]
      const label = opts.label ?? 'edit'
      if (label === 'type' && last?.label === 'type' && now - last.t < 1500) {
        last.after = this.paras
        last.selAfter = sel
        last.t = now
      } else this.history.push({ before, after: this.paras, selBefore: this.input.lastSel ?? sel, selAfter: sel, whole: this.input.selectingAll, label, t: now })
      this.future = []
    }
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.changedSinceCommit = true
    this.onDirty?.()
    clearTimeout(this.timer)
    this.timer = setTimeout(() => this.commitInBackground(), 400)
    this.onChange?.()
    this.emitState(this.state(sel))
  }

  undo() {
    const e = this.history.pop()
    if (!e) return this.onPast?.(false)
    this.future.push(e)
    // (the selection comes back as what it was: that of a select-all, which a command takes to mean all the text)
    if (e.whole) this.input.holdNext(e.selBefore)
    this.restore(e.before, e.selBefore)
  }
  redo() {
    const e = this.future.pop()
    // (with something typed here since, the presentation has nothing to bring back)
    if (!e) return this.history.length ? undefined : this.onPast?.(true)
    this.history.push(e)
    this.restore(e.after, e.selAfter)
  }
  private restore(paras: EPara[], sel: Sel) {
    this.paras = paras
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.changedSinceCommit = true
    this.onDirty?.()
    clearTimeout(this.timer)
    this.timer = setTimeout(() => this.commitInBackground(), 400)
    this.onChange?.()
    this.emitState(this.state(sel))
  }

  /** typed, and not yet in the presentation */
  get unwritten() {
    return this.changedSinceCommit || this.commits.length > 0
  }

  private commitInBackground() {
    void this.commit().catch((e) => console.error('[office-engine] slide edit failed', e))
  }

  /** Flush the debounce and any edits made while an earlier commit was in flight. */
  async flush() {
    do {
      await this.commit()
    } while (this.changedSinceCommit || this.commits.length)
  }

  commit(): Promise<void> {
    clearTimeout(this.timer)
    if (this.sid >= 0 && this.changedSinceCommit) {
      this.changedSinceCommit = false
      const specs = specsOf(this.paras)
      const json = JSON.stringify(specs)
      // (an input method that ended with nothing, typing taken back before it was sent: nothing to say, see `written`)
      if (json !== this.written) {
        this.written = json
        this.commits.push({ slide: this.slide, part: this.part, sid: this.sid, cell: this.cell, paras: this.paras, specs, size: this.textSize(), step: this.step })
        this.step = false
      }
    }
    if (!this.committing) {
      this.committing = this.drainCommits().finally(() => {
        this.committing = undefined
        if (this.unwritten) return
        this.retake()
        this.onWritten?.()
      })
    }
    return this.committing
  }

  /**
   * What the text takes as drawn, for a box that grows to it (measured in a copy, which no box holds in). Where the
   * shape keeps its text in a rectangle, that of the size it will get wraps the lines: measured again until the two agree.
   */
  private textSize(): TextSize | undefined {
    const { body } = this
    if (this.cell || body?.autofit !== 'shape' || body.vert || (body.cols && body.cols.n > 1)) return undefined
    if (this.paras === this.first?.paras) return this.first.size
    const box = this.input.root?.closest<HTMLElement>('.de-txt')
    if (!box?.isConnected || !box.parentElement) return undefined
    const copy = box.cloneNode(true) as HTMLElement
    Object.assign(copy.style, { visibility: 'hidden', boxSizing: 'border-box', inset: '0 auto auto 0', width: body.wrap ? '100%' : 'max-content', height: 'auto' })
    box.parentElement.appendChild(copy)
    const [l, t, r, b] = body.ins
    const measure = (left: number, right: number) => {
      Object.assign(copy.style, { padding: `${t}px ${r + right}px ${b}px ${l + left}px` })
      const { width, height } = getComputedStyle(copy)
      return { w: parseFloat(width), h: parseFloat(height) }
    }
    const shape = this.shape?.(this.slide, this.sid)
    let size: TextSize
    if (!body.wrap) size = measure(0, 0)
    else {
      let at = shape?.box.h ?? 0
      let sides = (shape && frameOfText(shape, shape.box.w, at)) ?? [0, 0, 0, 0]
      size = { h: measure(sides[0], sides[2]).h }
      for (let i = 0; shape && i < 12; i++) {
        const next = heightFor(shape, shape.box.w, size.h)
        if (next === undefined) break
        const then = frameOfText(shape, shape.box.w, next) ?? [0, 0, 0, 0]
        if (Math.abs(then[0] - sides[0]) + Math.abs(then[2] - sides[2]) < 0.25) break
        // (two heights whose lines ask for one another: the taller of them holds the text)
        if (i > 6 && next < at) break
        at = next
        sides = then
        size = { h: measure(sides[0], sides[2]).h }
      }
    }
    copy.remove()
    return size
  }

  private async drainCommits() {
    while (this.commits.length) {
      const c = this.commits[0]
      if ('run' in c) {
        this.commits.shift()
        await c.run()
        continue
      }
      // (where its slide is now; -1: the slide is gone, and what was typed on it with it)
      const at = () => {
        const slides = this.client.info?.pptx?.slides
        return c.part && slides ? slides.findIndex((s) => s.path === c.part) : c.slide
      }
      const slide = at()
      if (slide < 0) {
        this.commits.shift()
        continue
      }
      let model: SlideModel
      try {
        model = await this.client.call('pptx.setText', slide, c.sid, c.specs, c.cell, c.step, c.size)
      } catch (e) {
        // Retain a failed snapshot for retry, including after the active shape changes: but not for ever. An edit the
        // worker refuses every time would fail every save from here on, the edits made after it never written.
        c.failed = (c.failed ?? 0) + 1
        if (c.failed >= MAX_COMMIT_TRIES) this.commits.shift()
        this.written = ''
        throw e
      }
      this.commits.shift()
      const now = at()
      if (now >= 0) this.onCommitted?.(now, model)
      this.adopt(c.paras, c.sid, c.cell, model)
    }
  }

  /**
   * The paragraphs are drawn as the slide read after they were written shows them: bullets, numbers, sizes and margins
   * are the parser's to say. Nothing else changes but the size the toolbar says, which is the one drawn: what a key does
   * and what is written are as if nothing was read.
   * Only while they are still the ones written (an edit since is read back in its turn), and not while an input method
   * is composing in them: its end is an edit, and so read back too.
   */
  private adopt(sent: EPara[], sid: number, cell: [number, number] | undefined, model: SlideModel) {
    const body = this.sid === sid && this.cell?.[0] === cell?.[0] && this.cell?.[1] === cell?.[1] ? textOf(model, sid, cell) : undefined
    if (body) {
      this.known = said(body)
      // (what was written is in this one too: what others wrote before it was written over)
      this.latest = model
    }
    if (this.sid < 0 || this.paras !== sent || this.input.isComposing) return
    const read = textOf(model, sid, cell)?.paras
    if (read?.length !== sent.length) return
    this.paras = sent.map((p, i) => ({ ...p, look: { para: read[i], pp: p.pp }, runs: viewed(p.runs, read[i].runs, read[i].lvl ?? 0) }))
    this.onChange?.()
    // (the toolbar's size is the one drawn)
    this.emitState(this.state())
  }

  // ---------------------------------------------------------------- formatting

  /**
   * Gives the selected text a format, run by run (`patch`): text and fields. A paragraph without any takes it on the
   * mark at its end; with only a caret it is for what is typed there next.
   */
  private restyle(patch: (p: EPara, r: RRun) => Patch) {
    const sel = this.input.sel()
    if (!sel) return
    if (collapsed(sel)) {
      const here = this.input.placed(sel).a
      const p = this.para(here.pa)
      const at = lookTyped(this, here) ?? this.mark(p)
      // (with what was already chosen for what is typed here)
      const { s, d } = patch(p, this.pend ? { ...formatted(at, this.pend.s, this.pend.d), view: undefined } as ERun : at)
      this.pend = { s: { ...this.pend?.s, ...s }, d: { ...this.pend?.d, ...d }, at: here }
      this.input.restore(sel)
      this.emitState(this.state(sel))
      return
    }
    const [a, b] = ordered(this, sel)
    const pas = this.span(a.pa, b.pa)
    const marked = new Set(this.commandParas(sel))
    const fmt = (p: EPara) => (r: RRun) => {
      if (!formats(r)) return r
      const { s, d } = patch(p, r)
      return formatted(r, s, d)
    }
    const next = pas.map((pa, i) => {
      const p = this.para(pa)
      if (!p.runs.length) return marked.has(pa) ? { ...p, caret: fmt(p)(this.mark(p)) } : p
      return this.withRuns(p, mapRange(p.runs, i === 0 ? a.o : 0, i === pas.length - 1 ? b.o : plen(p.runs), fmt(p)))
    })
    this.replace(pas, next, sel, { label: 'format' })
  }

  format(s: Partial<RunStyle>, d: PRunSet) {
    // (underline switched on here is a single line: the kind the file had is not the one written)
    if (d.u !== undefined) s = { ...s, uStyle: undefined }
    this.restyle(() => ({ s, d }))
  }

  toggle(key: 'b' | 'i' | 'u' | 'strike') {
    const st = this.state()
    const on = !(st && st[key])
    this.format({ [key]: on }, { [key]: on })
  }

  /** what the box shrinks its text by: sizes are drawn and held by it, and written and told without it */
  private get shrink() {
    return this.body?.fontScale ?? 1
  }
  private fileSize(drawnSize: number): number {
    return Math.round((drawnSize / this.shrink) * 100) / 100
  }

  /** `sz`: the size as the file counts it, before a box shrinks its text */
  setSize(sz: number) {
    this.format({ sz: sz * this.shrink }, { sz })
  }
  /** each run one size larger or smaller than its own */
  stepSize(d: 1 | -1) {
    this.restyle((p, r) => {
      const sz = stepSize(this.fileSize(drawnStyle(p, r).sz ?? p.base.endSz), d)
      return { s: { sz: sz * this.shrink }, d: { sz } }
    })
  }
  setColor(c: string | null) {
    // (a color set takes the place of a gradient and of no fill)
    this.format({ color: c ?? undefined, grad: undefined, hollow: undefined }, { color: c })
  }
  setFont(name: string) {
    this.format({ font: cssFont(name) }, { font: name })
  }

  /**
   * The paragraphs a paragraph command (alignment, list, indent, line spacing) changes. A triple click, or Shift+↓ from
   * the start of a line, ends the selection at the start of the next paragraph: nothing of that one is selected. (All of
   * the text is, an empty last paragraph too.)
   */
  private commandParas(sel: Sel): string[] {
    const [a, b] = ordered(this, sel)
    const pas = this.span(a.pa, b.pa)
    return pas.length > 1 && !b.o && !this.input.selectingAll ? pas.slice(0, -1) : pas
  }

  setAlign(algn: TPara['algn']) {
    const sel = this.input.sel()
    if (!sel) return
    const pas = this.commandParas(sel)
    this.replace(pas, pas.map((pa) => ({ ...this.para(pa), algn, algnSet: true })), sel, { label: 'align' })
  }

  /** applies a paragraph-level change to the selected paragraphs */
  private paraOp(fn: (p: EPara) => EPara, label: string, list?: 'bullet' | 'number' | 'none') {
    const sel = this.input.sel()
    if (!sel) return
    const pas = this.commandParas(sel)
    if (list && pas.every((pa) => bulletOf(this.para(pa)) === list)) return
    const next = pas.map((pa) => fn(this.para(pa)))
    // (nothing changes: that is no step to undo)
    if (next.every((p, i) => p === this.para(pas[i]))) return
    this.replace(pas, next, sel, { label })
  }

  /** Host API setter; the built-in toolbar retains toggleBullet. */
  setList(kind: 'bullet' | 'number' | null) {
    const next = kind ?? 'none'
    this.paraOp((p) => this.listed(p, next), 'bullet', next)
  }

  /** switching a list off leaves a paragraph that is in none as it is, its indents too */
  private listed(p: EPara, kind: 'bullet' | 'number' | 'none'): EPara {
    return kind === 'none' && bulletOf(p) === 'none' ? p : { ...p, pp: { ...p.pp, bullet: kind } }
  }

  toggleBullet(kind: 'bullet' | 'number') {
    const st = this.state()
    const next = st?.bullet === kind ? 'none' : kind
    this.paraOp((p) => this.listed(p, next), 'bullet')
  }

  indentLevel(d: 1 | -1) {
    this.paraOp((p) => {
      const lvl = Math.max(0, Math.min(8, lvlOf(p) + d))
      return lvl === lvlOf(p) ? p : { ...p, pp: { ...p.pp, lvl } }
    }, 'indent')
  }

  /**
   * Tab / Shift+Tab: the level of a list item, and of paragraphs selected whole or several at once (the keys of the
   * Increase / Decrease indent buttons), the next / previous cell in a table. Anywhere else Tab types a tab and Shift+Tab
   * does nothing.
   */
  tab(sel: Sel, shift: boolean): boolean {
    if (this.cell) {
      this.onCellMove?.(shift ? -1 : 1)
      return true
    }
    const items = this.commandParas(sel).filter((pa) => bulletOf(this.para(pa)) !== 'none')
    if (!items.length && !holdsParas(this, sel)) return shift
    this.indentLevel(shift ? -1 : 1)
    return true
  }

  setLineSpacing(x: number) {
    this.paraOp((p) => ({ ...p, pp: { ...p.pp, lnPct: x } }), 'spacing')
  }

  setHighlight(c: string | null) {
    this.format({ hl: c ?? undefined }, { hl: c })
  }

  toggleBaseline(kind: 'sup' | 'sub') {
    const cur = this.state()?.baseline ?? 0
    const v = kind === 'sup' ? (cur > 0 ? 0 : 30) : cur < 0 ? 0 : -25
    this.format({ baseline: v || undefined }, { baseline: v || null })
  }

  /** Takes away what was set on the text itself: it looks as its level, style and layout give it */
  clearFormat() {
    this.restyle((p, r) => {
      const { sym: _sym, math: _math, ...s } = styleOf(drawn(p).base.plain ?? { sz: p.base.endSz })
      // (a link keeps its own look: underlined, in the link color)
      if (linked(r) !== undefined) {
        delete s.u
        delete s.color
      }
      return { s, d: { ...UNSET, clear: true } }
    })
  }

  state(sel = this.input.sel()): PptxFormat | null {
    if (!sel || this.sid < 0) return null
    sel = this.input.placed(sel)
    const [a] = ordered(this, sel)
    const p = this.para(a.pa)
    if (!p) return null
    // (the run the selection starts with, a field as any other)
    const [before, after] = splitRuns(p.runs, a.o)
    const run = (collapsed(sel) ? lookTyped(this, a) : (after.find(formats) ?? [...before].reverse().find(formats))) ?? this.mark(p)
    const set = collapsed(sel) ? this.pend?.s : undefined
    const s = { ...((run.s ?? {}) as RunStyle), ...set }
    // The size is the one on screen without the shrinking of its box: as the file counts it
    const drawnSize = set?.sz ?? drawnStyle(p, run).sz
    return {
      b: !!s.b,
      i: !!s.i,
      u: !!s.u,
      strike: !!s.strike,
      sz: drawnSize && this.fileSize(drawnSize),
      color: s.color,
      font: s.font,
      algn: p.algn,
      hl: s.hl,
      baseline: s.baseline,
      bullet: bulletOf(p),
      lvl: lvlOf(p),
      lnPct: p.pp?.lnPct ?? p.base.lnPct,
    }
  }

  onSelection(sel: Sel | null) {
    if (sel && this.pend && !this.input.composingAt(this.pend.at) && (sel.a.pa !== this.pend.at.pa || sel.a.o !== this.pend.at.o)) this.pend = null
    this.emitState(sel ? this.state(sel) : null)
  }

  shortcut?: (e: KeyboardEvent) => boolean
}
