import { cssFont } from '../../core/fonts'
import { listCounter } from '../../core/pptx/numbering'
import type { TextSize } from '../../core/pptx/fit'
import type { PParaSpec, PRunSet, SlideModel, TextBody, TPara, TRun } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { getSel, lookTyped, opDelete, opInsertRuns, ordered, RichInput, type ReplaceOpts, type RichHost } from '../edit/input'
import { collapsed, formatRange, normalize, plen, runAt, sliceRuns, type RRun, type Sel } from '../edit/rich'

/** clipboard type of a selection with fields or equations (see `copy`) */
const CLIP = 'application/x-office-engine-slide-text'

type RunStyle = Omit<TRun, 'text' | 'br' | 'fld' | 'src' | 'href' | 'rp'>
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

const styleOf = (r: TRun): RunStyle => ({ sz: r.sz, b: r.b, i: r.i, u: r.u, strike: r.strike, color: r.color, font: r.font, baseline: r.baseline, caps: r.caps, smallCaps: r.smallCaps, uStyle: r.uStyle, spc: r.spc, sym: r.sym, math: r.math, hl: r.hl })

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
  const sz = (first && drawnStyle(p, first).sz) ?? base.endSz
  // approximate the look of edited bullets / levels until the slide is read again (see `adopt`)
  const relisted = p.pp?.bullet !== seen?.bullet
  const look = base.bullet ?? (hasText(p) ? base.emptyBullet : undefined)
  let bullet = !relisted ? look : p.pp?.bullet === 'none' ? undefined : { text: '•', sz, color: look?.color }
  if (num !== undefined && bullet) bullet = { ...bullet, text: num }
  const shift = (lvl - (base.lvl ?? 0)) * 48
  const hang = relisted && p.pp?.bullet !== 'none' && !look ? 27 : 0
  return {
    ...base,
    ver: p.ver,
    bullet,
    marL: Math.max(0, base.marL + shift + hang),
    indent: hang ? -hang : base.indent,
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
  private pend: { s: Partial<RunStyle>; d: PRunSet; at: { pa: string; o: number } } | null = null
  private timer: ReturnType<typeof setTimeout> | undefined
  private changedSinceCommit = false
  private commits: { slide: number; sid: number; cell?: [number, number]; paras: EPara[]; specs: PParaSpec[]; size?: TextSize; failed?: number; step: boolean }[] = []
  /** the next edit written begins an undo step of its own: the text was just entered */
  private step = true
  /** the text as the edit began, and the size of its box: undone to it, the box is that size again */
  private first?: { paras: EPara[]; size?: TextSize }
  /** says of clipboard data that it was copied from the text now edited */
  private clip = ''
  private committing?: Promise<void>
  onChange?: () => void
  onCommitted?: (slide: number, model: SlideModel) => void
  onDirty?: () => void
  /** all that was typed is in the presentation (see `onDirty`: typed, and written a moment later) */
  onWritten?: () => void
  onState?: (s: PptxFormat | null) => void
  /** Tab / Shift+Tab in a table cell: go to the next / previous cell */
  onCellMove?: (d: 1 | -1) => void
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

  begin(slide: number, sid: number, body: TextBody, cell?: [number, number], box?: TextSize) {
    this.end()
    this.slide = slide
    this.sid = sid
    this.cell = cell
    this.body = body
    this.paras = (body.paras.length ? body.paras : [{ algn: 'left', marL: 0, indent: 0, spcBef: 0, spcAft: 0, runs: [], endSz: 18 } as TPara]).map(toEdit)
    this.first = { paras: this.paras, size: box && { w: box.w, h: box.h } }
    this.history = []
    this.future = []
    this.pend = null
    this.step = true
    this.clip = Math.random().toString(36).slice(2)
  }

  /** the slide list changed under the text (a collaborator's edit): it goes on in its slide, now the one at `slide` */
  moveSlide(slide: number) {
    this.slide = slide
    // the slides are drawn again: the caret returns to where it was
    this.pendingSel = this.input.lastSel ?? this.pendingSel
  }

  end() {
    clearTimeout(this.timer)
    if (this.sid >= 0 && this.changedSinceCommit) this.commitInBackground()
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
  withRuns(p: EPara, runs: RRun[]): EPara {
    return { ...p, runs }
  }
  split(p: EPara, left: RRun[], right: RRun[]): [EPara, EPara] {
    return [
      { ...p, runs: left },
      { ...p, runs: right, caret: right.length ? undefined : runAt(left, plen(left)) ?? p.caret },
    ]
  }
  join(a: EPara, _b: EPara, runs: RRun[]): EPara {
    return { ...a, runs }
  }
  defaultRun(p: EPara): Partial<RRun> | undefined {
    if (p.caret) return { ...p.caret, text: '' }
    const last = [...p.runs].reverse().find((r) => r.t === 'text')
    return last ? { ...last, text: '' } : { t: 'text', s: { sz: p.base.endSz } }
  }
  pendingStyle() {
    return this.pend ? ({ s: this.pend.s, d: this.pend.d } as Partial<RRun>) : undefined
  }
  clearPending() {
    this.pend = null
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
      } else this.history.push({ before, after: this.paras, selBefore: this.input.lastSel ?? sel, selAfter: sel, label, t: now })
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
    if (!e) return
    this.future.push(e)
    this.restore(e.before, e.selBefore)
  }
  redo() {
    const e = this.future.pop()
    if (!e) return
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
      const specs: PParaSpec[] = this.paras.map((p) => ({
        k: p.k,
        algn: p.algnSet ? p.algn : undefined,
        ...p.pp,
        runs: p.runs.map((r) =>
          r.t === 'fld' ? { text: '', src: r.src as [number, number], fld: true } : { text: r.text ?? '', src: r.src as [number, number] | undefined, set: r.d as PRunSet | undefined },
        ),
      }))
      this.commits.push({ slide: this.slide, sid: this.sid, cell: this.cell, paras: this.paras, specs, size: this.textSize(), step: this.step })
      this.step = false
    }
    if (!this.committing) {
      this.committing = this.drainCommits().finally(() => {
        this.committing = undefined
        if (!this.unwritten) this.onWritten?.()
      })
    }
    return this.committing
  }

  /** what the text takes as drawn, for a box that grows to it (measured in a copy, which no box holds in) */
  private textSize(): TextSize | undefined {
    const { body } = this
    if (this.cell || body?.autofit !== 'shape' || body.vert || (body.cols && body.cols.n > 1)) return undefined
    if (this.paras === this.first?.paras) return this.first.size
    const box = this.input.root?.closest<HTMLElement>('.de-txt')
    if (!box?.isConnected || !box.parentElement) return undefined
    const copy = box.cloneNode(true) as HTMLElement
    Object.assign(copy.style, { visibility: 'hidden', boxSizing: 'border-box', inset: '0 auto auto 0', width: body.wrap ? '100%' : 'max-content', height: 'auto' })
    box.parentElement.appendChild(copy)
    const { width, height } = getComputedStyle(copy)
    copy.remove()
    return { ...(body.wrap ? {} : { w: parseFloat(width) }), h: parseFloat(height) }
  }

  private async drainCommits() {
    while (this.commits.length) {
      const c = this.commits[0]
      let model: SlideModel
      try {
        model = await this.client.call('pptx.setText', c.slide, c.sid, c.specs, c.cell, c.step, c.size)
      } catch (e) {
        // Retain a failed snapshot for retry, including after the active shape changes: but not for ever. An edit the
        // worker refuses every time would fail every save from here on, the edits made after it never written.
        c.failed = (c.failed ?? 0) + 1
        if (c.failed >= MAX_COMMIT_TRIES) this.commits.shift()
        throw e
      }
      this.commits.shift()
      this.onCommitted?.(c.slide, model)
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
    if (this.sid < 0 || this.paras !== sent || this.input.isComposing) return
    const read = textOf(model, sid, cell)?.paras
    if (read?.length !== sent.length) return
    this.paras = sent.map((p, i) => ({ ...p, look: { para: read[i], pp: p.pp }, runs: viewed(p.runs, read[i].runs, read[i].lvl ?? 0) }))
    this.onChange?.()
    // (the toolbar's size is the one drawn)
    this.emitState(this.state())
  }

  // ---------------------------------------------------------------- formatting

  format(s: Partial<RunStyle>, d: PRunSet) {
    // (underline switched on here is a single line: the kind the file had is not the one written)
    if (d.u !== undefined) s = { ...s, uStyle: undefined }
    const sel = this.input.sel()
    if (!sel) return
    if (collapsed(sel)) {
      this.pend = { s: { ...(this.pend?.s ?? {}), ...s }, d: { ...(this.pend?.d ?? {}), ...d }, at: sel.a }
      this.input.restore(sel)
      this.emitState(this.state(sel))
      return
    }
    const [a, b] = ordered(this, sel)
    const pas = this.span(a.pa, b.pa)
    const next = pas.map((pa, i) => {
      const p = this.para(pa)
      const from = i === 0 ? a.o : 0
      const to = i === pas.length - 1 ? b.o : plen(p.runs)
      return this.withRuns(p, formatRange(p.runs, from, to, s, d))
    })
    this.replace(pas, next, sel, { label: 'format' })
  }

  toggle(key: 'b' | 'i' | 'u' | 'strike') {
    const st = this.state()
    const on = !(st && st[key])
    this.format({ [key]: on }, { [key]: on })
  }

  setSize(sz: number) {
    this.format({ sz }, { sz })
  }
  setColor(c: string | null) {
    this.format({ color: c ?? undefined }, { color: c })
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
    this.replace(pas, pas.map((pa) => fn(this.para(pa))), sel, { label })
  }

  /** Host API setter; the built-in toolbar retains toggleBullet. */
  setList(kind: 'bullet' | 'number' | null) {
    const next = kind ?? 'none'
    this.paraOp((p) => ({ ...p, pp: { ...p.pp, bullet: next } }), 'bullet', next)
  }

  toggleBullet(kind: 'bullet' | 'number') {
    const st = this.state()
    const next = st?.bullet === kind ? 'none' : kind
    this.paraOp((p) => ({ ...p, pp: { ...p.pp, bullet: next } }), 'bullet')
  }

  indentLevel(d: 1 | -1) {
    this.paraOp((p) => ({ ...p, pp: { ...p.pp, lvl: Math.max(0, Math.min(8, lvlOf(p) + d)) } }), 'indent')
  }

  /**
   * Tab / Shift+Tab: the level of a list item (the keys of the Increase / Decrease indent buttons), the next / previous
   * cell in a table. Anywhere else Tab types a tab and Shift+Tab does nothing.
   */
  tab(sel: Sel, shift: boolean): boolean {
    if (this.cell) {
      this.onCellMove?.(shift ? -1 : 1)
      return true
    }
    const items = this.commandParas(sel).filter((pa) => bulletOf(this.para(pa)) !== 'none')
    if (!items.length) return shift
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

  clearFormat() {
    this.format({ b: false, i: false, u: false, strike: false, hl: undefined, baseline: undefined }, { b: false, i: false, u: false, strike: false, hl: null, baseline: null })
  }

  state(sel = this.input.sel()): PptxFormat | null {
    if (!sel || this.sid < 0) return null
    const [a] = ordered(this, sel)
    const p = this.para(a.pa)
    if (!p) return null
    const run = collapsed(sel) ? lookTyped(this, a) : runAt(p.runs, a.o + 1)
    const set = collapsed(sel) ? this.pend?.s : undefined
    const s = { ...((run?.s ?? {}) as RunStyle), ...set }
    // The size is the one on screen, which the steps and a typed number start from. Not in a text read shrunk to fit its
    // box: what was read is the shrunk size there, not the one the file gives the run.
    const sz = run && set?.sz === undefined && !this.body?.fontScale ? drawnStyle(p, run).sz : s.sz
    return {
      b: !!s.b,
      i: !!s.i,
      u: !!s.u,
      strike: !!s.strike,
      sz,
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
    if (sel && this.pend && (sel.a.pa !== this.pend.at.pa || sel.a.o !== this.pend.at.o)) this.pend = null
    this.emitState(sel ? this.state(sel) : null)
  }

  shortcut?: (e: KeyboardEvent) => boolean
}
