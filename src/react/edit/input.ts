/**
 * Controlled contentEditable: the DOM is only a view. Every mutation is taken from
 * `beforeinput` (cancelled) and applied to the model through a RichHost; IME
 * composition (Vietnamese Telex/VNI, CJK…) is committed on `compositionend`. It cannot be cancelled: the input method
 * writes into the DOM, and is kept to one paragraph element while it does (see `setAside`).
 */
import { collapsed, deleteRange, fieldUnits, insertText, linkOf, linkOver, lookAt, marksAt, nextBoundary, normalize, plen, prevBoundary, runAt, runsText, shiftPa, sliceRuns, staying, splitRuns, outOfField, outOfInstruction, outOfLink, standing, standsAt, withMarks, type Pos, type RRun, type Sel } from './rich'
import { cmd, isApple, keyOf } from '../common/keys'

export interface RichPara {
  runs: RRun[]
}

export interface ReplaceOpts {
  label?: string
  /** rebuild paragraph DOM (after IME composition mutated it) */
  remount?: boolean
  /** how many characters at the start of the first paragraph and at the end of the last one the edit did not touch (below 0: not known) */
  keep?: [head: number, tail: number]
  /** how the new text looks is a guess: the paragraph is converted again (DOCX) */
  want?: boolean
}

/**
 * A note whose mark is text: its reference is at `at` and shows nothing, the mark is [at + 1, end). `live`: the places of
 * its letters that are not marked as deleted
 */
export interface NoteMark {
  at: number
  end: number
  live: number[]
}

export interface RichHost<P extends RichPara = RichPara> {
  para(pa: string): P | undefined
  /** inclusive list of paragraph addresses from a to b in one container, or null */
  span(a: string, b: string): string[] | null
  prev(pa: string): string | undefined
  next(pa: string): string | undefined
  cmp(a: string, b: string): number
  /**
   * replace contiguous paragraphs; `sel` is the selection afterwards. Returns the selection it left when that is
   * another one: what a tracked change deletes is still there.
   */
  replace(pas: string[], next: P[], sel: Sel, opts?: ReplaceOpts): Sel | void
  withRuns(p: P, runs: RRun[]): P
  /** the link that goes on over the start (-1) or the end (1) of this paragraph: a page break in it cuts it (DOCX) */
  linkPast?(pa: string, dir: 1 | -1): string | undefined
  split(p: P, left: RRun[], right: RRun[], atEnd: boolean): [P, P]
  join(a: P, b: P, runs: RRun[]): P
  /** Delete at the end of a paragraph with no paragraph next to it (an empty one before a table); true when handled */
  deleteAtEnd?(pa: string, p: P): boolean
  /** Enter at offset 0 (above a table that begins the document); true when handled */
  enterAtStart?(pa: string, p: P): boolean
  /** Backspace at offset 0 (e.g. leave a list); true when handled */
  backspaceAtStart?(pa: string, p: P): boolean
  /** Tab inside a paragraph (e.g. indent list); true when handled. When not, Tab types a tab character */
  tab?(sel: Sel, shift: boolean): boolean
  /**
   * The input moved the caret itself (not the browser): an edit still to be drawn does not take it back. null: it holds
   * a select-all, which it draws again itself.
   */
  moved?(sel: Sel | null): void
  /** Enter in an empty paragraph (e.g. leave a list); true when handled */
  enterAtEmpty?(pa: string, p: P): boolean
  /** the box a task item begins with, not ticked: the item after it begins with one too (Markdown, where it is text); [] when it has none */
  taskBox?(p: P): RRun[]
  /** line breaks stay inside this paragraph (a code block): Enter and pasted lines make "\n", not paragraphs */
  keepsLines?(p: P): boolean
  /** Enter on the empty last line of such a paragraph: leave it for a new paragraph; true when handled */
  leaveLines?(pa: string, p: P): boolean
  /** the notes with a mark of their own in a paragraph: whoever edits has the reference and the mark for one (see `markWhole`) */
  noteMarks?(p: P): NoteMark[]
  /** ArrowRight / ArrowLeft with a caret that may have to leave a container (a table); true when handled */
  arrow?(sel: Sel, dir: 1 | -1): boolean
  /** ArrowDown / ArrowUp, likewise: a caret on the last or first line of a container may have to leave it */
  arrowLine?(sel: Sel, dir: 1 | -1): boolean
  /** copy / cut: puts the selection on the clipboard from the model; true when handled (the browser's own copy is skipped) */
  copy?(sel: Sel, data: DataTransfer, cut: boolean): boolean
  /** a selection is being dragged: what the browser's own copy of the page would not take along goes into `data` */
  drag?(sel: Sel, data: DataTransfer): void
  undo(): void
  redo(): void
  toggle?(key: 'b' | 'i' | 'u'): void
  shortcut?(e: KeyboardEvent): boolean
  /** style for text typed into an empty paragraph */
  defaultRun?(p: P): Partial<RRun> | undefined
  /** paste with formatting / files; true when handled */
  pasteRich?(sel: Sel, data: DataTransfer): boolean
  /** caret style for the next typed text (set after formatting a collapsed selection) */
  pendingStyle?(): Partial<RRun> | undefined
  clearPending?(): void
  /** what the look of all text of a paragraph hangs on, besides what is set on the text: its style, the level of its list */
  styleKey?(p: P): string
  onSelection?(sel: Sel | null): void
  /** the whole document (select all); null when there is nothing to select */
  all?(): Sel | null
  /** the paragraph that takes text before (-1) or after (1) this one in the whole document, in a table or not */
  beyond?(pa: string, dir: 1 | -1): string | undefined
  /** moves the caret (or the selection) there and shows it; with it the caret is kept in the text (see `RichInput.keepIn`) */
  goTo?(sel: Sel): void
  /** all of the text is selected (see `RichInput.selectingAll`) */
  allSelected?(): boolean
  /** deletes a range that spans other blocks (tables): applies the change and returns the caret, or null when unsupported */
  deleteAcross?(s: Pos, e: Pos): Pos | null
  /** an IME composition ended and its text was put in: what waited for the end of it can be applied */
  composed?(): void
}

const NAV = new Set(['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'])
/** keys that only hold or switch a modifier */
const MODIFIER_KEYS = new Set(['Shift', 'Control', 'Alt', 'Meta', 'AltGraph', 'CapsLock', 'NumLock', 'ScrollLock', 'Fn', 'FnLock', 'Hyper', 'Super', 'Symbol', 'SymbolLock', 'OS'])

export function ordered(host: RichHost, s: Sel): [Pos, Pos] {
  const c = host.cmp(s.a.pa, s.f.pa)
  if (c < 0 || (c === 0 && s.a.o <= s.f.o)) return [s.a, s.f]
  return [s.f, s.a]
}

/** `sel` goes over the end of a paragraph, or takes in all of one: Tab indents what it is in, as in Word (a tab character would take its place) */
export function holdsParas(host: RichHost, sel: Sel): boolean {
  const [s, e] = ordered(host, sel)
  if (s.pa !== e.pa) return true
  const p = host.para(s.pa)
  return !!p && !collapsed(sel) && !s.o && e.o >= plen(p.runs)
}

const caret = (p: Pos): Sel => ({ a: p, f: p })
/** the paragraph element a DOM node is in */
const paraOf = (n: Node | null | undefined) => (n && (n.nodeType === 1 ? (n as Element) : n.parentElement))?.closest<HTMLElement>('[data-pa]') ?? null

/** what `el` and everything in it hold now; the call returned puts that back, with the same nodes */
function keepDom(el: Node): () => void {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT)
  const kept: [Node, string | null, Node[]][] = []
  for (let n: Node | null = el; n; n = walker.nextNode()) kept.push([n, n.nodeValue, Array.from(n.childNodes)])
  return () => {
    for (const [n, text, children] of kept) {
      if (text !== null && n.nodeValue !== text) n.nodeValue = text
      if (n.childNodes.length !== children.length || children.some((c, i) => n.childNodes[i] !== c)) (n as Element).replaceChildren(...children)
    }
  }
}
const sameSel = (a: Sel, b: Sel) => a.a.pa === b.a.pa && a.a.o === b.a.o && a.f.pa === b.f.pa && a.f.o === b.f.o

// ---------------------------------------------------------------- model operations

interface Plan<P extends RichPara> {
  pas: string[]
  paras: P[]
  at: Pos
  /** the deletion is already applied (block-level, see RichHost.deleteAcross) */
  applied?: boolean
  /** see `ReplaceOpts.keep` */
  keep?: [head: number, tail: number]
}

/** a place between a note's reference and its mark is the one before both: what is put in there would be read as the mark */
const beforeMark = <P extends RichPara>(host: RichHost<P>, p: P, o: number) => (host.noteMarks?.(p).some((m) => m.at + 1 === o) ? o - 1 : o)

/**
 * The range to delete, such that a note's reference goes with the last of its mark, and not without it (it is not seen).
 * What is left of a mark is what is not marked as deleted already.
 */
function markWhole<P extends RichPara>(host: RichHost<P>, p: P, from: number, to: number): [number, number] {
  if (from === to) return [from, to]
  let [a, b] = [from, to]
  for (const m of host.noteMarks?.(p) ?? []) {
    if (b <= m.at || a >= m.end) continue
    // (a key at the reference: the letter after it is meant)
    if (a === m.at && b === a + 1) b = Math.min(m.end, nextBoundary(runsText(p.runs), b))
    if (!m.live.some((o) => o < a || o >= b)) a = Math.min(a, m.at)
    else if (b === m.at + 1) b = m.at
    else if (a === m.at) a++
  }
  return [a, b]
}

/** Removes the selected content (in memory); null when the selection spans containers. */
function planDelete<P extends RichPara>(host: RichHost<P>, sel: Sel): Plan<P> | null {
  const [s, e] = ordered(host, sel)
  if (s.pa === e.pa) {
    const p = host.para(s.pa)
    if (!p) return null
    const [a, b] = markWhole(host, p, s.o, e.o)
    return { pas: [s.pa], paras: [host.withRuns(p, deleteRange(p.runs, a, b))], at: { pa: s.pa, o: a }, keep: [a, plen(p.runs) - b] }
  }
  const list = host.span(s.pa, e.pa)
  if (!list) {
    const at = host.deleteAcross?.(s, e)
    const p = at && host.para(at.pa)
    return at && p ? { pas: [at.pa], paras: [p], at, applied: true } : null
  }
  const first = host.para(list[0])!
  const last = host.para(list[list.length - 1])!
  const [o] = markWhole(host, first, s.o, plen(first.runs))
  const [, end] = markWhole(host, last, 0, e.o)
  // (what the range takes is looked at as one: a field may begin in one of the paragraphs and end in another)
  const all = list.flatMap((pa) => host.para(pa)?.runs ?? [])
  const runs = normalize([...splitRuns(first.runs, o)[0], ...staying(all, o, plen(all) - plen(last.runs) + end), ...splitRuns(last.runs, end)[1]])
  return { pas: list, paras: [host.join(first, last, runs)], at: { pa: s.pa, o }, keep: [o, plen(last.runs) - end] }
}

export function opDelete(host: RichHost, sel: Sel, opts?: ReplaceOpts) {
  const within = linkIn(host, sel)
  const held = heldIn(host, sel)
  const gone = goneFrom(host, sel)
  const plan = planDelete(host, sel)
  if (!plan || plan.applied) return
  const now = host.replace(plan.pas, plan.paras, caret(plan.at), { keep: plan.keep, ...opts })
  mend(host, now ? now.f : plan.at, within, held ?? null, gone)
}

/**
 * Where an end of a link was deleted, or typed over, and the caret still is: what is typed there puts that end right (a
 * letter of it corrected) and is part of the link, unlike what is typed beside a link the caret was put next to. `held`:
 * where the first character deleted there stood: what is typed in its place stands there too (a content control emptied
 * and filled again).
 */
const mending = new WeakMap<RichHost, { id: string; o: number; link?: string; held?: unknown }>()

/**
 * Where text was deleted, and the caret still is: the run its first character was in. What is typed there goes on in that
 * look, though none of the text that had it is left (the first letter of a bold word corrected), as in Word. `style`:
 * what the paragraph was then (`RichHost.styleKey`). With another style, given here or by someone else, the look is not
 * that of its text any more.
 */
const goingOn = new WeakMap<RichHost, { id: string; o: number; style: string | undefined; run: RRun }>()

const styleAt = (host: RichHost, pa: string) => {
  const p = host.para(pa)
  return p && host.styleKey?.(p)
}

/**
 * The paragraph a line begins in when `pos` is at its start; undefined when text is before it. (What is marked as deleted
 * is not there: struck text at the start, and paragraphs before it with their marks.)
 */
function lineStart(host: RichHost, { pa, o }: Pos): string | undefined {
  const deleted = (tc: object | undefined) => (tc as { k?: string } | undefined)?.k === 'del'
  while (sliceRuns(host.para(pa)?.runs ?? [], 0, o).every((r) => deleted(r.tc))) {
    const prev = host.prev(pa)
    const p = prev === undefined ? undefined : (host.para(prev) as (RichPara & { end?: object }) | undefined)
    if (!deleted(p?.end)) return pa
    pa = prev!
    o = plen(p!.runs)
  }
  return undefined
}

/**
 * What text typed or pasted over `sel` takes the place of. A triple click, or Shift+↓ from the start of a paragraph, ends
 * the selection at the start of a later one, of which nothing is selected: that one (`next`) stays a paragraph of its
 * own. (Not with all of the text selected, where an empty last paragraph goes too; and a deletion takes the paragraph's
 * end along.)
 */
export function typedOver(host: RichHost, sel: Sel): { sel: Sel; next?: string } {
  const [s, e] = ordered(host, sel)
  if (s.pa === e.pa || host.allSelected?.() || lineStart(host, s) === undefined || !host.span(s.pa, e.pa)) return { sel }
  const next = lineStart(host, e)
  const last = next === undefined || host.cmp(next, s.pa) <= 0 ? undefined : host.prev(next)
  return last === undefined ? { sel } : { sel: { a: s, f: { pa: last, o: plen(host.para(last)!.runs) } }, next }
}

/** the look of what starts at `a` of `runs` and is about to be deleted; undefined: an object, or a link (what is typed where one was is not in it) */
function lookGone(runs: RRun[], a: number, b: number): RRun | undefined {
  const run = sliceRuns(runs, a, b)[0]
  if (run?.t !== 'text' || linkOf(run) !== undefined) return undefined
  const { tc: _tc, cm: _cm, ...look } = run
  return { ...look, text: '' }
}

/** the same for the selection `sel` */
function goneFrom(host: RichHost, sel: Sel): RRun | undefined {
  const [s, e] = ordered(host, sel)
  const runs = host.para(s.pa)?.runs ?? []
  return lookGone(runs, s.o, e.pa === s.pa ? e.o : plen(runs))
}

/** the look the caret at `sel` keeps from what was deleted there (see `goingOn`) */
function lookKept(host: RichHost, sel: Sel): RRun | undefined {
  const g = goingOn.get(host)
  return g && collapsed(sel) && g.o === sel.a.o && g.id === idAt(host, sel.a.pa) && g.style === styleAt(host, sel.a.pa) ? g.run : undefined
}

/**
 * What names the paragraph at `pa`: in a document its id, as someone else's paragraph put in above gives it another
 * address (the parts a page break cuts it into share the id: which of them it is, too).
 */
function idAt(host: RichHost, pa: string): string {
  const pidOf = (at: string | undefined) => (at === undefined ? undefined : (host.para(at) as { pid?: number } | undefined)?.pid)
  const pid = pidOf(pa)
  if (pid === undefined) return pa
  let part = 0
  for (let at = host.prev(pa); pidOf(at) === pid; at = host.prev(at!)) part++
  return `#${pid}/${part}`
}

/** the link `text` put at `sel` goes on in though it is at an edge: one being put right (see `mending`), one that goes on past a page break */
function linkIn(host: RichHost, sel: Sel, text = ''): string | undefined {
  const [s, e] = ordered(host, sel)
  const runs = host.para(s.pa)?.runs ?? []
  if (!collapsed(sel)) return linkOver(runs, s.o, e.pa === s.pa ? e.o : undefined)
  const m = mending.get(host)
  // (a word put right: with a space the text goes on beside the link)
  if (m?.link !== undefined && m.o === s.o && m.id === idAt(host, s.pa) && !/^\s/.test(text)) return m.link
  const [l, r] = splitRuns(runs, s.o)
  const past = !r.length ? host.linkPast?.(s.pa, 1) : !l.length ? host.linkPast?.(s.pa, -1) : undefined
  return past !== undefined && linkOf(l[l.length - 1] ?? r[0]) === past ? past : undefined
}

/** the run whose look text typed with the caret at `at` takes: what the toolbar shows there */
export function lookTyped(host: RichHost, at: Pos): RRun | undefined {
  const sel = caret(at)
  return lookKept(host, sel) ?? lookAt(host.para(at.pa)?.runs ?? [], at.o, linkIn(host, sel))
}

/** what is being put right at `at`, if the caret has not left it */
function mendingAt(host: RichHost, at: Pos) {
  const m = mending.get(host)
  return m && m.o === at.o && m.id === idAt(host, at.pa) ? m : undefined
}

/** where text put in place of `sel` stands (see `standing`): where what it replaces did */
function heldIn(host: RichHost, sel: Sel): unknown {
  if (collapsed(sel)) return mendingAt(host, sel.a)?.held ?? undefined
  const [s] = ordered(host, sel)
  return standsAt(splitRuns(host.para(s.pa)?.runs ?? [], s.o)[1][0])
}

/** where the character at `o` of `runs` stands */
const standsFrom = (runs: RRun[], o: number) => standsAt(splitRuns(runs, o)[1][0])

/**
 * An edit left the caret at `at`: in `link`, an end of it to be put right, and with the look `gone` of what it deleted
 * there. `held`: where that stood (`null`: nowhere in particular); undefined: nothing was deleted
 */
function mend(host: RichHost, at: Pos, link: string | undefined, held?: unknown, gone?: RRun) {
  const id = link === undefined && held === undefined && !gone ? '' : idAt(host, at.pa)
  if (link === undefined && held === undefined) mending.delete(host)
  else mending.set(host, { id, o: at.o, link, held })
  // (in a link that goes on, its look does)
  if (link !== undefined || !gone) goingOn.delete(host)
  else goingOn.set(host, { id, o: at.o, style: styleAt(host, at.pa), run: gone })
}

/** the caret is at `sel`: moved away from an end of a link being put right, or from where text was deleted, that is over */
function caretAt(host: RichHost, sel: Sel | null) {
  if (sel && goingOn.has(host) && !lookKept(host, sel)) goingOn.delete(host)
  const m = mending.get(host)
  if (m && sel && (sel.a.o !== m.o || idAt(host, sel.a.pa) !== m.id)) mending.delete(host)
}

/** what text takes the look of in a paragraph without any: not the link the last one there was in */
const plainRun = (host: RichHost, p: RichPara): RRun | undefined => {
  const r = host.defaultRun?.(p) as RRun | undefined
  return r && outOfLink(r)
}

function planAt(host: RichHost, sel: Sel, split = false): Plan<RichPara> | null {
  if (!collapsed(sel)) {
    const plan = planDelete(host, sel)
    if (plan && !plan.applied) plan.at = { pa: plan.at.pa, o: outOfInstruction(plan.paras[0].runs, plan.at.o, split) }
    return plan
  }
  const p = host.para(sel.a.pa)
  if (!p) return null
  let o = beforeMark(host, p, sel.a.o)
  // (where text was just deleted it is put back as it stood: a letter of a field's result corrected stays in it)
  if (!mendingAt(host, sel.a)) o = outOfField(p.runs, o)
  o = outOfInstruction(p.runs, o, split)
  return { pas: [sel.a.pa], paras: [p], at: { pa: sel.a.pa, o } }
}

/**
 * Inserts runs at the selection; `lines[i]` (i > 0) start new paragraphs.
 * `props[i]` can adjust the paragraph created for line i (e.g. heading style from pasted HTML). One line alone is a
 * paragraph where it goes into an empty one, elsewhere it is text of the paragraph it goes into.
 */
export function opInsertRuns(
  host: RichHost,
  sel: Sel,
  lines: RRun[][],
  // (`dress`: what becomes of a pasted run, given the run that typed text would be like)
  opts: ReplaceOpts & { lone?: boolean; dress?: (run: RRun, typed: RRun | undefined) => RRun } = {},
  props?: ((p: RichPara) => RichPara)[],
) {
  const over = typedOver(host, sel)
  sel = over.sel
  // (what is pasted ends with a line break: the paragraph after it is there already, and the caret goes to it)
  const next = lines.length > 1 && !plen(lines[lines.length - 1]) && !props?.[lines.length - 1] ? over.next : undefined
  const after = next === undefined ? undefined : host.para(next)
  if (after) lines = lines.slice(0, -1)
  const within = linkIn(host, sel)
  const held = heldIn(host, sel)
  const kept = lookKept(host, sel)
  const plan = planAt(host, sel, lines.length > 1 || !!after)
  if (!plan) return
  const p = plan.paras[0]
  const o = plan.at.o
  const [left, right] = splitRuns(p.runs, o)
  const near = kept ?? lookAt(p.runs, o, within) ?? plainRun(host, p)
  // the look of the neighbouring run, not its tracked change
  const fallback = near?.tc ? (({ tc: _tc, ...rest }) => rest as RRun)(near) : near
  // pasted runs join the comment threads covering both sides of the paste, nothing else
  const cm = marksAt(p.runs, o)
  const worn = (r: RRun) => (opts.dress ? opts.dress(r, fallback) : r.t === 'text' && !r.s && fallback ? { ...fallback, ...r, s: fallback.s, src: fallback.src } : r)
  const fill = (runs: RRun[]) => runs.map((r) => standing(withMarks(worn(r), cm), held))
  if (lines.length === 1 && !after) {
    const ins = fill(lines[0])
    const runs = normalize([...left, ...ins, ...right])
    // (`lone`: the line is a paragraph of its own, and `props[0]` is for it too, as for an empty one)
    const now = host.withRuns(p, runs)
    host.replace(plan.pas, [props?.[0] && (opts.lone || !plen(p.runs)) ? props[0](now) : now], caret({ pa: plan.at.pa, o: o + plen(ins) }), { label: 'paste', ...opts, keep: [o, plen(right)] })
    return
  }
  const out: RichPara[] = []
  let cur = host.withRuns(p, normalize([...left, ...fill(lines[0])]))
  if (props?.[0]) cur = props[0](cur)
  for (let i = 1; i < lines.length; i++) {
    const isLast = i === lines.length - 1
    const body = fill(lines[i])
    const [a, b0] = host.split(cur, cur.runs, normalize([...body, ...(isLast ? right : [])]), !isLast)
    out.push(a)
    cur = props?.[i] ? props[i](b0) : b0
  }
  out.push(cur)
  // (of the last paragraph nothing changed, nor of the line break before it)
  if (after) out.push(after)
  host.replace(after ? [...plan.pas, next!] : plan.pas, out, caret({ pa: shiftPa(plan.at.pa, out.length - 1), o: after ? 0 : plen(fill(lines[lines.length - 1])) }), { label: 'paste', ...opts, keep: [o, after ? plen(after.runs) + 1 : plen(right)] })
}

export function opInsert(host: RichHost, sel: Sel, text: string, opts?: ReplaceOpts) {
  const chosen = sel
  if (text) sel = typedOver(host, sel).sel
  const within = linkIn(host, sel, text)
  const held = heldIn(host, sel)
  const kept = lookKept(host, sel)
  const gone = text ? undefined : (kept ?? goneFrom(host, sel))
  const plan = planAt(host, sel)
  if (!plan) return
  const style = host.pendingStyle?.()
  host.clearPending?.()
  const p = plan.paras[0]
  const o = plan.at.o
  // (a vertical tab is a line break within its paragraph: PowerPoint and Word write Shift+Enter so in plain text)
  const lines = text.replace(/\r\n?/g, '\n').split('\n').map((l) => l.replace(/\v/g, '\n'))
  if (lines.length === 1 || opts?.label === 'linebreak' || host.keepsLines?.(p)) {
    // (a code block keeps pasted lines as its own)
    const t = lines.join('\n')
    const runs = insertText(p.runs, o, t, style, plainRun(host, p), within, kept, held)
    // (typed out of a link: how it looks without that is the document's to say)
    const look = linkOf(kept ?? lookAt(p.runs, o, within))
    const want = linkOf(runAt(p.runs, o) ?? (host.defaultRun?.(p) as RRun | undefined)) !== look
    const at = { pa: plan.at.pa, o: o + t.length }
    const now = host.replace(plan.pas, [host.withRuns(p, runs)], caret(at), { label: 'type', ...(want ? { want } : {}), ...opts, keep: [o, plen(p.runs) - o] })
    // (nothing put in: what was there is still being put right)
    mend(host, now ? now.f : at, look === within && !/\s/.test(text) ? within : undefined, t ? undefined : (held ?? null), gone)
    return
  }
  const base = (style ? { ...(kept ?? lookAt(p.runs, o, within) ?? plainRun(host, p) ?? {}), ...style } : undefined) as RRun | undefined
  opInsertRuns(host, chosen, lines.map((l) => (l ? [{ ...(base ?? {}), t: 'text', text: l } as RRun] : [])), opts)
}

export function opEnter(host: RichHost, sel: Sel) {
  const at = host.para(sel.a.pa)
  // (in a code block Enter is a new line of the same paragraph)
  const plan = planAt(host, sel, !(at && host.keepsLines?.(at)))
  if (!plan) return
  const p = plan.paras[0]
  const box = host.taskBox?.(p) ?? []
  const boxed = plen(box)
  // Enter in an empty paragraph of a list ends the list (Word, Docs)
  if (collapsed(sel) && plen(p.runs) <= boxed && host.enterAtEmpty?.(sel.a.pa, p)) return
  if (collapsed(sel) && !plan.at.o && host.enterAtStart?.(sel.a.pa, p)) return
  if (host.keepsLines?.(p)) {
    // a code block: a new line, indented as the one before; on an empty last line, out of the block
    const text = runsText(p.runs)
    const o = plan.at.o
    if (collapsed(sel) && o === text.length && text.endsWith('\n') && host.leaveLines?.(sel.a.pa, p)) return
    const start = text.lastIndexOf('\n', o - 1) + 1
    const indent = collapsed(sel) ? /^[ \t]*/.exec(text.slice(start, o))![0] : ''
    opInsert(host, sel, '\n' + indent, { label: 'linebreak' })
    return
  }
  if (boxed) {
    // (before the text of the item: an empty one comes above it, and it keeps its own box, ticked or not)
    const o = plan.at.o > boxed ? plan.at.o : 0
    const [l, r] = splitRuns(p.runs, o)
    const [a, b] = host.split(p, o ? l : box, o ? normalize([...box, ...r]) : r, o >= plen(p.runs))
    host.replace(plan.pas, [a, b], caret({ pa: shiftPa(plan.at.pa, 1), o: boxed }), { label: 'enter', keep: [o, plen(r)] })
    return
  }
  const [l, r] = splitRuns(p.runs, plan.at.o)
  const [a, b] = host.split(p, l, r, plan.at.o >= plen(p.runs))
  host.replace(plan.pas, [a, b], caret({ pa: shiftPa(plan.at.pa, 1), o: 0 }), { label: 'enter', keep: [plan.at.o, plen(r)] })
}

export function opBackspace(host: RichHost, sel: Sel, word = false) {
  if (!collapsed(sel)) return opDelete(host, sel)
  const { pa } = sel.a
  let { o } = sel.a
  const p = host.para(pa)
  if (!p) return
  // (a field's marks are not seen and stay: the key goes past them to what is before the caret on the page)
  const marks = fieldUnits(p.runs)
  while (marks.has(o - 1)) o--
  if (o > 0) {
    const text = runsText(p.runs)
    let from = prevBoundary(text, o)
    if (word) {
      const m = /(\S+\s*|\s+)$/.exec(text.slice(0, o))
      if (m) from = o - m[0].length
    }
    // (after a note's reference and before its mark: what is seen before the caret is what is before both)
    const at = beforeMark(host, p, o)
    if (at < o && !word) return opBackspace(host, caret({ pa, o: at }))
    const [a, b] = markWhole(host, p, from, o)
    const now = host.replace([pa], [host.withRuns(p, deleteRange(p.runs, a, b))], caret({ pa, o: a }), { label: 'delete', keep: [a, plen(p.runs) - b] })
    mend(host, now ? now.f : { pa, o: a }, linkOver(p.runs, a, b), standsFrom(p.runs, a) ?? null, lookGone(p.runs, a, b))
    return
  }
  if (host.backspaceAtStart?.(pa, p)) return
  const prev = host.prev(pa)
  const pp = prev ? host.para(prev) : undefined
  if (!prev || !pp) return
  const merged = host.join(pp, p, normalize([...pp.runs, ...p.runs]))
  host.replace([prev, pa], [merged], caret({ pa: prev, o: plen(pp.runs) }), { label: 'merge', keep: [plen(pp.runs), plen(p.runs)] })
}

export function opDeleteForward(host: RichHost, sel: Sel, word = false) {
  if (!collapsed(sel)) return opDelete(host, sel)
  const { pa } = sel.a
  let { o } = sel.a
  const p = host.para(pa)
  if (!p) return
  const len = plen(p.runs)
  // (as Backspace goes past a field's marks)
  const marks = fieldUnits(p.runs)
  while (marks.has(o)) o++
  if (o < len) {
    const text = runsText(p.runs)
    let to = nextBoundary(text, o)
    if (word) {
      const m = /^(\s*\S+|\s+)/.exec(text.slice(o))
      if (m) to = o + m[0].length
    }
    const [a, b] = markWhole(host, p, o, to)
    const kept = lookKept(host, sel)
    const now = host.replace([pa], [host.withRuns(p, deleteRange(p.runs, a, b))], caret({ pa, o: a }), { label: 'delete', keep: [a, len - b] })
    // (the look at the caret is not the one of what is after it)
    mend(host, now ? now.f : { pa, o: a }, linkOver(p.runs, a, b), standsFrom(p.runs, a) ?? null, kept)
    return
  }
  const next = host.next(pa)
  const np = next ? host.para(next) : undefined
  if (!next || !np) return void host.deleteAtEnd?.(pa, p)
  const merged = host.join(p, np, normalize([...p.runs, ...np.runs]))
  host.replace([pa, next], [merged], caret({ pa, o }), { label: 'merge', keep: [len, plen(np.runs)] })
}

// ---------------------------------------------------------------- DOM mapping

/** the object span (a text box) a run span is inside of, within `stop` */
const objAbove = (s: Element, stop: Element): HTMLElement | null => {
  const up = s.parentElement?.closest<HTMLElement>('[data-o]')
  return up && up !== stop && stop.contains(up) ? up : null
}

function runSpan(n: Node | null, stop: Element): HTMLElement | null {
  const el = n && (n.nodeType === 1 ? (n as Element) : n.parentElement)
  let s = el?.closest('[data-o]') as HTMLElement | null
  if (!s || !stop.contains(s)) return null
  // inside a text box (its paragraphs have runs of their own): the box is the run of this paragraph
  for (let up = objAbove(s, stop); up; up = objAbove(s, stop)) s = up
  return s
}

function spanEnd(s: HTMLElement): number {
  const o = Number(s.dataset.o)
  if (s.hasAttribute('data-obj')) return o + 1
  if (s.hasAttribute('data-empty')) return o
  return o + (s.textContent?.length ?? 0)
}

/** the run spans of a paragraph element itself: not those of the paragraphs inside a text box anchored in it */
const ownSpans = (pel: HTMLElement): HTMLElement[] => Array.from(pel.querySelectorAll<HTMLElement>('[data-o]')).filter((s) => !objAbove(s, pel))

/** the offsets [from, to] a paragraph element shows: all of them, or those of its part when the paragraph is split */
const partOf = (el: HTMLElement): [number, number] => [Number(el.dataset.from ?? 0), el.dataset.to === undefined ? Infinity : Number(el.dataset.to)]

/**
 * The element of paragraph `pa` that shows offset `o`. A paragraph split across pages has one element per part, each
 * with the offsets it holds (`data-from`, `data-to`: absent for the first and the last). Where two parts meet the
 * offset is in both: the later one (the start of its first line), or with `upstream` the earlier one (the end of its
 * last line). Null when no element of the paragraph shows `o` (its page is not rendered).
 */
export function paraEl(root: ParentNode, pa: string, o: number, upstream = false): HTMLElement | null {
  let pick: HTMLElement | null = null
  for (const el of root.querySelectorAll<HTMLElement>(`[data-pa="${pa}"]`)) {
    const [from, to] = partOf(el)
    if (o >= from && o <= to && !(upstream && pick)) pick = el
  }
  return pick
}

/** the caret at a place is at the end of a part of its paragraph (the next part starts there) */
function atPartEnd(root: HTMLElement, node: Node | null, pos: Pos | null): boolean {
  const el = node && (node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest<HTMLElement>('[data-pa]')
  return !!el && !!pos && root.contains(el) && el.dataset.to !== undefined && pos.o === Number(el.dataset.to)
}

/**
 * DOM ranges over the offsets [a, b) of paragraph `pa`: one for each part of it shown, so that a range over the end of
 * a page does not take in what is between the parts (footer, header).
 */
export function paraRanges(root: HTMLElement, pa: string, a: number, b: number): Range[] {
  return rangesIn(root.querySelectorAll<HTMLElement>(`[data-pa="${pa}"]`), a, b)
}

/** `paraRanges` over the elements of a paragraph however they are found */
export function rangesIn(els: Iterable<HTMLElement>, a: number, b: number): Range[] {
  const out: Range[] = []
  for (const el of els) {
    const [from, to] = partOf(el)
    const x = Math.max(a, from)
    const y = Math.min(b, to)
    if (y < x || (y === x && b > a)) continue
    const s = domIn(el, x)
    const e = domIn(el, y)
    const r = document.createRange()
    r.setStart(s[0], s[1])
    r.setEnd(e[0], e[1])
    out.push(r)
  }
  return out
}

/** The text position at a point of the window, else the end of the paragraph nearest in height: where something dropped there goes. */
export function posAtPoint(root: HTMLElement, x: number, y: number): Pos | null {
  const at = pointIn(root, x, y)
  const pos = at && root.contains(at[0]) ? posFromDom(root, ...at) : null
  if (pos) return pos
  // no text there (between pages, beside them, on a header): the end of the paragraph nearest in height
  let best: HTMLElement | null = null
  let least = Infinity
  for (const p of root.querySelectorAll<HTMLElement>('[data-pa]')) {
    const r = p.getBoundingClientRect()
    const d = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0
    if (d < least) [best, least] = [p, d]
  }
  return best && posFromDom(root, best, best.childNodes.length)
}

/** a stretch of a paragraph on one line: the offsets [o, end) of it, or text whose offsets start at `o` */
interface Piece {
  box: DOMRect
  o: number
  end: number
  text?: Text
}

/** what a paragraph element shows, line by line in the order of its text; a floating picture is on no line */
function piecesOf(el: HTMLElement): Piece[] {
  const out: Piece[] = []
  for (const s of ownSpans(el)) {
    const o = Number(s.dataset.o)
    if (s.hasAttribute('data-obj') || s.hasAttribute('data-empty')) {
      const css = getComputedStyle(s)
      const box = s.getBoundingClientRect()
      if (css.float === 'none' && css.position !== 'absolute' && box.height) out.push({ box, o, end: spanEnd(s) })
      continue
    }
    let at = o
    const walker = document.createTreeWalker(s, NodeFilter.SHOW_TEXT)
    for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
      const r = document.createRange()
      r.selectNodeContents(t)
      for (const box of r.getClientRects()) if (box.height) out.push({ box, o: at, end: at + t.length, text: t })
      at += t.length
    }
  }
  return out
}

/** a place in the text found from a point; `wrapped`: the end of a line that goes on in the next one, which starts at the same offset */
interface Place {
  pos: Pos
  wrapped?: boolean
}

/** The place in paragraph element `el` on the line nearest to the height `y`: at `x`, else the end of the line `x` is beside. */
function placeOnLine(root: HTMLElement, el: HTMLElement, x: number, y: number): Place {
  const pa = el.dataset.pa!
  const [from, to] = partOf(el)
  const pieces = piecesOf(el)
  const off = (b: DOMRect) => (y < b.top ? b.top - y : y > b.bottom ? y - b.bottom : 0)
  let near: Piece | undefined
  for (const p of pieces) if (!near || off(p.box) < off(near.box)) near = p
  if (!near) return { pos: { pa, o: from } }
  const mid = (near.box.top + near.box.bottom) / 2
  const line = pieces.filter((p) => p.box.top <= mid && p.box.bottom >= mid)
  const left = Math.min(...line.map((p) => p.box.left))
  const right = Math.max(...line.map((p) => p.box.right))
  if (x > left && x < right) {
    const at = pointIn(root, x, mid)
    const pos = at && el.contains(at[0]) ? posFromDom(root, ...at) : null
    if (pos) return { pos }
  }
  const rtl = getComputedStyle(el).direction === 'rtl'
  /** the first character of a text on this line (`past`: on a later one); its length when there is none */
  const first = ({ text, o }: Piece, past: boolean) => {
    const r = document.createRange()
    let a = 0
    let b = text!.length
    while (a < b) {
      const m = (a + b) >> 1
      r.setStart(text!, m)
      r.setEnd(text!, m + 1)
      const box = r.getClientRects()[0]
      // (a character that is not drawn, a space the line break took, belongs to the line before)
      if (box && box.height && (past ? box.top > mid : box.bottom >= mid)) b = m
      else a = m + 1
    }
    return o + a
  }
  if (x > (left + right) / 2 === rtl) {
    const p = line[0]
    return { pos: { pa, o: p.text ? first(p, false) : p.o } }
  }
  const p = line[line.length - 1]
  let o = p.text ? first(p, true) : p.end
  // (before the line break that ends the line, not after it)
  if (p.text && p.text.data[o - p.o - 1] === '\n') return { pos: { pa, o: o - 1 } }
  if (p.text && /[\ud800-\udbff]/.test(p.text.data[o - p.o - 1] ?? '')) o++
  const last = pieces[pieces.length - 1]
  return { pos: { pa, o }, wrapped: o === to || last.box.top > mid }
}

const elementAt = (root: HTMLElement, x: number, y: number) => (root.getRootNode() as Document | ShadowRoot).elementFromPoint(x, y)

/** what the browser has at a point of the window */
function pointIn(root: HTMLElement, x: number, y: number): [Node, number] | null {
  const scope = root.getRootNode()
  const doc = root.ownerDocument as Document & { caretPositionFromPoint?: (x: number, y: number, o?: { shadowRoots: ShadowRoot[] }) => { offsetNode: Node; offset: number } | null }
  const at = doc.caretPositionFromPoint?.(x, y, scope instanceof ShadowRoot ? { shadowRoots: [scope] } : undefined)
  if (at) return [at.offsetNode, at.offset]
  const range = doc.caretRangeFromPoint?.(x, y)
  return range ? [range.startContainer, range.startOffset] : null
}

/**
 * The place in the text for a point beside it (a page margin, a header, between two pages): on the nearest line of the
 * page and the column there, at the end the point is beside; in the empty part of a cell, of that cell. `takes`: which
 * paragraph elements take text.
 */
export function placeBeside(root: HTMLElement, x: number, y: number, takes: (el: HTMLElement) => boolean): Place | null {
  const cell = elementAt(root, x, y)?.closest<HTMLElement>('td')
  const inCell = cell && root.contains(cell) ? Array.from(cell.querySelectorAll<HTMLElement>('[data-pa]')).filter(takes) : []
  const all = inCell.length ? inCell : Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).filter(takes)
  const nearest = (els: HTMLElement[], across: boolean) => {
    let best: HTMLElement | undefined
    let least = [Infinity, Infinity]
    for (const el of els) {
      const r = el.getBoundingClientRect()
      const dx = x < r.left ? r.left - x : x > r.right ? x - r.right : 0
      const dy = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0
      const d = across ? [dx, dy] : [dy, dx]
      if (d[0] < least[0] || (d[0] === least[0] && d[1] < least[1])) [best, least] = [el, d]
    }
    return best
  }
  const within = (name: string, els: HTMLElement[], across: boolean) => {
    const boxes = new Set(els.flatMap((el) => el.closest<HTMLElement>(name) ?? []))
    const box = boxes.size > 1 ? nearest([...boxes], across) : undefined
    return box ? els.filter((el) => box.contains(el)) : els
  }
  const el = nearest(within('.de-page-col', within('.de-page', all, false), true), false)
  return el ? placeOnLine(root, el, x, y) : null
}

/**
 * The end of a selection that is before a table, in no paragraph (Chromium, a triple click on the paragraph above it):
 * the end of the text before the table.
 */
function aboveTable(root: HTMLElement, node: Node, offset: number): Pos | null {
  if (offset || node.nodeType !== 1 || !(node as Element).classList.contains('de-tbl-wrap')) return null
  let last: HTMLElement | undefined
  for (const p of root.querySelectorAll<HTMLElement>('[data-pa]')) {
    if (!(p.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING)) break
    last = p
  }
  return last ? posFromDom(root, last, last.childNodes.length) : null
}

export function posFromDom(root: HTMLElement, node: Node, offset: number): Pos | null {
  const start = node.nodeType === 1 ? (node as Element) : node.parentElement
  const pel = start?.closest('[data-pa]') as HTMLElement | null
  if (!pel && node === root) {
    // A point counted in the editing root itself, before or after its paragraphs: what Firefox gives for "select all"
    // (Chromium puts the ends inside the text). The start of the paragraph it is before, the end of the last one.
    let p: HTMLElement | null = null
    for (let c: Node | null = root.childNodes[offset] ?? null; c && !p; c = c.nextSibling) {
      if (c.nodeType === 1) p = (c as Element).matches('[data-pa]') ? (c as HTMLElement) : (c as Element).querySelector<HTMLElement>('[data-pa]')
    }
    if (p) return { pa: p.dataset.pa!, o: Number(p.dataset.from ?? 0) }
    const all = root.querySelectorAll<HTMLElement>('[data-pa]')
    const last = all[all.length - 1]
    if (!last) return null
    const spans = ownSpans(last)
    return { pa: last.dataset.pa!, o: spans.length ? spanEnd(spans[spans.length - 1]) : Number(last.dataset.from ?? 0) }
  }
  if (!pel || !root.contains(pel)) return null
  const pa = pel.dataset.pa!
  if (!runSpan(node, pel)) {
    // boundary between runs: end of the last run span before the point (the start of the part when none is)
    const r = document.createRange()
    r.setStart(node, offset)
    r.collapse(true)
    let o = Number(pel.dataset.from ?? 0)
    for (const sp of ownSpans(pel)) {
      if (r.comparePoint(sp, sp.childNodes.length) < 0) o = spanEnd(sp)
      else break
    }
    return { pa, o }
  }
  const span = runSpan(node, pel)!
  const base = Number(span.dataset.o)
  if (span.hasAttribute('data-empty')) return { pa, o: base }
  if (span.hasAttribute('data-obj')) return { pa, o: offset > 0 || node !== span ? base + 1 : base }
  if (node.nodeType === 3) {
    let o = 0
    const walker = document.createTreeWalker(span, NodeFilter.SHOW_TEXT)
    for (let t = walker.nextNode(); t; t = walker.nextNode()) {
      if (t === node) return { pa, o: base + o + Math.min(offset, (t.textContent ?? '').length) }
      o += t.textContent?.length ?? 0
    }
    return { pa, o: base + o }
  }
  // an element inside the run (a code block's colored token): the text of the run before that point
  if (node !== span) {
    const r = (node.ownerDocument ?? document).createRange()
    r.setStart(span, 0)
    r.setEnd(node, offset)
    return { pa, o: base + r.toString().length }
  }
  // offset is a child index inside the span
  let o = 0
  for (let i = 0; i < Math.min(offset, span.childNodes.length); i++) o += span.childNodes[i].textContent?.length ?? 0
  return { pa, o: base + o }
}

export function domFromPos(root: HTMLElement, pos: Pos, upstream = false): [Node, number] | null {
  const pel = paraEl(root, pos.pa, pos.o, upstream)
  return pel && domIn(pel, pos.o)
}

/** the DOM place of offset `o` in a paragraph element (or the part of one that holds it) */
function domIn(pel: HTMLElement, at: number): [Node, number] {
  const pos = { o: at }
  const spans = ownSpans(pel)
  if (!spans.length) return [pel, pel.childNodes.length]
  let pick: HTMLElement | undefined
  // (the empty line a line break leaves at the end of a paragraph, not the end of the line before)
  const tail = spans[spans.length - 1]
  if (tail.hasAttribute('data-empty') && pos.o >= Number(tail.dataset.o)) pick = tail
  for (const s of pick ? [] : spans) {
    const o = Number(s.dataset.o)
    const end = spanEnd(s)
    if (pos.o >= o && pos.o <= end) {
      pick = s
      // prefer the left run at boundaries unless it is an object
      if (pos.o < end || !s.hasAttribute('data-obj')) break
    }
  }
  pick ??= spans[spans.length - 1]
  const o = Number(pick.dataset.o)
  if (pick.hasAttribute('data-obj') || pick.hasAttribute('data-empty')) {
    const parent = pick.parentNode!
    const idx = Array.prototype.indexOf.call(parent.childNodes, pick)
    if (pick.hasAttribute('data-empty')) {
      const t = pick.firstChild
      return t ? [t, 0] : [parent, idx]
    }
    return [parent, pos.o > o ? idx + 1 : idx]
  }
  let rem = Math.max(0, pos.o - o)
  const walker = document.createTreeWalker(pick, NodeFilter.SHOW_TEXT)
  let last: Node | null = null
  for (let t = walker.nextNode(); t; t = walker.nextNode()) {
    const n = t.textContent?.length ?? 0
    if (rem <= n) return [t, rem]
    rem -= n
    last = t
  }
  return last ? [last, last.textContent?.length ?? 0] : [pick, 0]
}

/** Selection object that can see into the shadow root containing `node` (web component embeds). */
export function getSel(node: Node): Selection | null {
  const rn = node.getRootNode() as (ShadowRoot & { getSelection?: () => Selection | null }) | Document
  if (typeof ShadowRoot !== 'undefined' && rn instanceof ShadowRoot && typeof rn.getSelection === 'function') return rn.getSelection()
  return (node.ownerDocument ?? document).getSelection()
}

interface SelPoints {
  anchorNode: Node | null
  anchorOffset: number
  focusNode: Node | null
  focusOffset: number
}

/** both ends of the selection, as nodes inside the shadow root containing `root` when there is one */
export function selPoints(root: HTMLElement): SelPoints | null {
  const rn = root.getRootNode()
  const s = getSel(root)
  if (!s) return null
  if (typeof ShadowRoot !== 'undefined' && rn instanceof ShadowRoot && s.anchorNode && !root.contains(s.anchorNode)) {
    // standard path for shadow trees (Safari / Firefox / new Chrome)
    const gc = (s as Selection & { getComposedRanges?: (o: { shadowRoots: ShadowRoot[] }) => StaticRange[] }).getComposedRanges
    const r = gc?.call(s, { shadowRoots: [rn] })[0]
    if (r) return { anchorNode: r.startContainer, anchorOffset: r.startOffset, focusNode: r.endContainer, focusOffset: r.endOffset }
  }
  // Firefox selects the cells of a table dragged over as cells: a range around each one, counted in its row. Read as
  // the selection from the start of the first cell to the end of the last one.
  const row = (n: Node | null) => n?.nodeType === 1 && (n as Element).tagName === 'TR'
  if (s.rangeCount > 1 || row(s.anchorNode) || row(s.focusNode)) {
    const first = s.getRangeAt(0)
    const last = s.getRangeAt(s.rangeCount - 1)
    const [anchorNode, anchorOffset] = intoCell(first.startContainer, first.startOffset, false)
    const [focusNode, focusOffset] = intoCell(last.endContainer, last.endOffset, true)
    return { anchorNode, anchorOffset, focusNode, focusOffset }
  }
  return s
}

/** a point counted in a table row (before / after a cell of it): the start of the cell's first paragraph, the end of its last */
function intoCell(node: Node, offset: number, end: boolean): [Node, number] {
  if (node.nodeType !== 1 || (node as Element).tagName !== 'TR') return [node, offset]
  const cell = node.childNodes[end ? offset - 1 : offset] as Element | undefined
  const paras = cell?.querySelectorAll?.('[data-pa]')
  const p = paras?.length ? paras[end ? paras.length - 1 : 0] : undefined
  return p ? [p, end ? p.childNodes.length : 0] : [node, offset]
}

// ---------------------------------------------------------------- controller

const attachedInputs = new WeakMap<HTMLElement, RichInput>()

/** Return keyboard focus from a toolbar field to the editor's current model selection. */
export function focusWithSelection(element: HTMLElement) {
  const input = attachedInputs.get(element)
  const selection = input?.formatSelection()
  element.focus({ preventScroll: true })
  if (selection) input?.restore(selection)
}

/** both ends of the selection are in paragraphs */
function inParas(root: HTMLElement): boolean {
  const s = selPoints(root)
  return !!s && !!paraOf(s.anchorNode) && !!paraOf(s.focusNode)
}

const sameLine = (a: DOMRect | null, b: DOMRect | null) => !!a && !!b && a.top < b.bottom && b.top < a.bottom

export class RichInput {
  root: HTMLElement | null = null
  private composing: Sel | null = null
  /** the composition was kept away from a DOM selection: takes its text out of the DOM, selects again what was */
  private putBack: (() => void) | null = null
  private justComposed = ''
  private raf = 0
  private last: Sel | null = null
  /** the last selection known; assigning it makes it the selection (what an edit asked for no longer holds) */
  get lastSel(): Sel | null {
    return this.last
  }
  set lastSel(sel: Sel | null) {
    this.last = sel
    this.expected = null
  }
  /** A live formatting target remains valid while a focused host control owns DOM focus. */
  private formatTarget: Sel | null = null
  private attachedRoot: HTMLElement | null = null
  private commandSelection: Sel | null = null
  formatting = false
  /** select all: the model selection covers every paragraph, the DOM one only what is rendered (`acts`: when it was made) */
  private override: { model: Sel; dom: Sel; acts: number } | null = null
  /** presses in the text and keys that move the caret, so far: what the reader does to the selection comes with one */
  private acts = 0
  /**
   * A select-all of a host without `all`, which draws all of its text: the DOM selection it made. It is held while that
   * is the selection, whatever keys are pressed (copy, a function key); a press in the text ends it, as a triple click
   * before an empty last paragraph has the same two ends.
   */
  private whole: Sel | null = null
  /** the selection a select-all had, to be one again when it is next put back (Undo) */
  private back: Sel | null = null
  holdNext(sel: Sel) {
    this.back = sel
  }
  /** the pointer is down in the text */
  private held = false
  /** the press of the mouse that made the selection there is: where the mouse is now, and the end that stays put when that was made beside the text; `fresh`: the browser's own answer to it is not looked at yet; `off`: it was made outside the pages */
  private press: { to: [x: number, y: number]; base?: Pos; clicks: number; fresh: boolean; off: boolean } | null = null
  /** the key that is about to move the caret, and from where */
  private step: { by: 'char' | 'line' | 'page'; dir: 1 | -1; extend: boolean; from: Sel } | null = null
  private onAct = () => {
    this.acts++
    this.held = true
  }
  private onRelease = () => {
    this.held = false
  }
  /**
   * The caret an edit asked for, until the DOM shows it: the next key press can come before the view is rebuilt, and
   * the DOM caret is then still where the edit was made (typing without a pause across a paragraph break).
   */
  private expected: Sel | null = null
  /** where the DOM selection last was in a paragraph: a view update that removes this node leaves the caret on the page element */
  private seen: Node | null = null
  /** a selection change was not followed yet when the input was detached: the next attach reads the selection */
  private missedSel = false
  /**
   * The caret was last seen at the end of a part of a paragraph split across pages (the end of a page), not at the
   * start of the next part, which is the same offset: a caret put back there (after typing) stays on that side.
   */
  private upstream = false

  constructor(private host: RichHost) {}

  attach(root: HTMLElement) {
    if (this.root === root) return
    this.detach()
    if (this.attachedRoot !== root) this.clearSelection()
    this.attachedRoot = root
    this.root = root
    attachedInputs.set(root, this)
    root.addEventListener('beforeinput', this.onBeforeInput)
    root.addEventListener('compositionstart', this.onCompStart)
    root.addEventListener('compositionend', this.onCompEnd)
    root.addEventListener('keydown', this.onKeyDown)
    root.addEventListener('mousedown', this.onMouseDown)
    root.addEventListener('pointerdown', this.onAct)
    root.addEventListener('selectstart', this.onSelectStart)
    root.addEventListener('focus', this.onFocus)
    root.addEventListener('copy', this.onCopy)
    root.addEventListener('cut', this.onCopy)
    root.addEventListener('dragstart', this.onDragStart)
    document.addEventListener('selectionchange', this.onSelChange)
    document.addEventListener('pointerup', this.onRelease, true)
    document.addEventListener('pointercancel', this.onRelease, true)
    document.addEventListener('mousedown', this.onPressAnywhere, true)
    document.addEventListener('mousemove', this.onMouseMove)
    // a selection change whose frame a detach cancelled (a re-render re-attaching in between) is followed now
    if (this.missedSel) {
      this.missedSel = false
      this.onSelChange()
    }
  }

  detach() {
    const r = this.root
    if (!r) return
    if (attachedInputs.get(r) === this) attachedInputs.delete(r)
    r.removeEventListener('beforeinput', this.onBeforeInput)
    r.removeEventListener('compositionstart', this.onCompStart)
    r.removeEventListener('compositionend', this.onCompEnd)
    r.removeEventListener('keydown', this.onKeyDown)
    r.removeEventListener('mousedown', this.onMouseDown)
    r.removeEventListener('pointerdown', this.onAct)
    r.removeEventListener('selectstart', this.onSelectStart)
    r.removeEventListener('focus', this.onFocus)
    r.removeEventListener('copy', this.onCopy)
    r.removeEventListener('cut', this.onCopy)
    r.removeEventListener('dragstart', this.onDragStart)
    document.removeEventListener('selectionchange', this.onSelChange)
    document.removeEventListener('pointerup', this.onRelease, true)
    document.removeEventListener('pointercancel', this.onRelease, true)
    document.removeEventListener('mousedown', this.onPressAnywhere, true)
    document.removeEventListener('mousemove', this.onMouseMove)
    this.held = false
    if (this.raf) this.missedSel = true
    cancelAnimationFrame(this.raf)
    this.raf = 0 // or the next selection change waits forever for a frame that was cancelled
    this.root = null
    this.expected = null
    this.seen = null
    this.press = null
    this.step = null
  }

  clearSelection() {
    // (text of another box, which may have a caret at the same place)
    mending.delete(this.host)
    goingOn.delete(this.host)
    this.override = null
    this.whole = null
    this.back = null
    this.formatTarget = null
    this.lastSel = null
    this.expected = null
    this.seen = null
  }

  get focused() {
    const root = this.root
    const active = (root?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement
    return !!root && (active === root || !!active && root.contains(active))
  }

  get isComposing() {
    return !!this.composing
  }

  readSel(): Sel | null {
    const root = this.root
    const s = root ? selPoints(root) : null
    if (!root || !s || !s.anchorNode || !s.focusNode) return null
    if (!root.contains(s.anchorNode) || !root.contains(s.focusNode)) return null
    let a = posFromDom(root, s.anchorNode, s.anchorOffset)
    let f = posFromDom(root, s.focusNode, s.focusOffset)
    if (a && !f) f = aboveTable(root, s.focusNode, s.focusOffset)
    else if (f && !a) a = aboveTable(root, s.anchorNode, s.anchorOffset)
    if (a && f) {
      this.seen = s.anchorNode
      this.upstream = atPartEnd(root, s.focusNode, f)
    }
    return a && f ? { a, f } : null
  }

  /** a paragraph element that takes text (not a copy of a table's header row, nor text that is only shown) */
  private takes = (el: HTMLElement): boolean => {
    const shut = el.closest('[contenteditable="false"]')
    return !(shut && this.root?.contains(shut)) && !!this.host.para(el.dataset.pa!)
  }

  /**
   * The caret and both ends of a selection are places in the text. The pages are one editing area with their margins,
   * headers and the gaps between them, and the browser goes there with the pointer and with the keys: what it then
   * shows is not the selection an edit goes by. An end put beside the text by the pointer goes to the line it is beside
   * (`placeBeside`); one moved out by a key, to the next text that way, else to the start or the end of the document.
   */
  private keepIn() {
    const root = this.root
    if (!root || !this.host.goTo || this.composing || this.override) return
    // (the view was built anew under the caret: `repair` puts it back)
    if (this.seen && !this.seen.isConnected) return
    const s = selPoints(root)
    const step = this.step
    this.step = null
    const inText = (n: Node | null) => {
      const el = paraOf(n)
      return !!el && root.contains(el)
    }
    if (step) {
      const now = this.readSel()
      // (Ctrl+← at the start of the document is the end of it for Chromium)
      const back = !!now && this.host.cmp(now.f.pa, step.from.f.pa) * step.dir < 0
      if (now && !back && (!collapsed(now) || (inText(s!.anchorNode) && inText(s!.focusNode)))) return
      // (the focus went to another field meanwhile: the caret is not taken from there)
      if (this.activeHost()) return
      const f = this.beyond(step, s?.focusNode ?? null)
      if (f) this.host.goTo(step.extend ? { a: step.from.a, f } : caret(f))
      return
    }
    const press = this.press
    // (a dialog the press opened has the focus: it is not taken from there)
    if (!press || !s?.anchorNode || !s.focusNode || this.activeHost()) return
    // text that is only shown can be selected to be copied
    const shut = (s.anchorNode.nodeType === 1 ? (s.anchorNode as Element) : s.anchorNode.parentElement)?.closest('[contenteditable="false"]')
    if (shut && root.contains(shut) && !shut.matches('.de-hf-zone')) return
    const [a, f] = [inText(s.anchorNode), inText(s.focusNode)]
    // (beside the text, but the browser found a place in it: in the empty part of a cell, below the last line. That one
    // counts, as for a press that is let go at once)
    if (press.fresh && a) press.base = undefined
    press.fresh = false
    if (a && f && !press.off && (!this.held || !press.base)) return
    // (three clicks end the selection before the next block, which is read as it is)
    if (press.clicks > 1 && this.readSel()) return
    const base = press.base ?? (a ? posFromDom(root, s.anchorNode, s.anchorOffset) : null)
    const end = f ? { pos: posFromDom(root, s.focusNode, s.focusOffset)! } : placeBeside(root, ...press.to, this.takes)
    if (!end) return
    this.put(press.off ? end.pos : (base ?? end.pos), end)
  }

  /** selects from `a` to a place found from a point; a caret at the end of a wrapped line is shown there, not on the next line */
  private put(a: Pos, { pos, wrapped }: Place) {
    const root = this.root!
    const sel = { a, f: pos }
    const now = this.readSel()
    if (now && sameSel(now, sel) && inParas(root)) return
    this.upstream = !!wrapped
    this.restore(sel)
    if (!wrapped || !collapsed(sel) || !pos.o) return
    const s = getSel(root)
    const at = domFromPos(root, { pa: pos.pa, o: pos.o - 1 })
    if (!s || !at) return
    s.collapse(at[0], at[1])
    s.modify('move', 'forward', 'lineboundary')
    const got = this.readSel()
    if (!got || !sameSel(got, sel)) this.restore(sel)
  }

  /** the place a key that left the text goes to; `node`: where the browser put the caret */
  private beyond({ by, dir, from }: NonNullable<RichInput['step']>, node: Node | null): Pos | null {
    const root = this.root!
    const { host } = this
    const all = host.all?.()
    if (!all) return null
    const edge = dir < 0 ? all.a : all.f
    const start = (pa: string, d: 1 | -1): Pos => ({ pa, o: d > 0 ? 0 : plen(host.para(pa)!.runs) })
    if (by === 'page') {
      const els = Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).filter(this.takes)
      if (dir > 0) els.reverse()
      const past = dir < 0 ? Node.DOCUMENT_POSITION_FOLLOWING : Node.DOCUMENT_POSITION_PRECEDING
      const el = node && root.contains(node) ? els.find((p) => node.compareDocumentPosition(p) & past) : els[0]
      return el ? { pa: el.dataset.pa!, o: dir < 0 ? partOf(el)[0] : Math.min(partOf(el)[1], plen(host.para(el.dataset.pa!)!.runs)) } : edge
    }
    const pa = host.beyond?.(from.f.pa, dir)
    if (pa === undefined) return edge
    const o = start(pa, dir)
    const el = by === 'line' && paraEl(root, pa, o.o)
    const x = this.caretBox(from.f)
    if (!el || !x) return o
    const box = el.getBoundingClientRect()
    return placeOnLine(root, el, x.left, dir > 0 ? box.top : box.bottom).pos
  }

  /** where a place in the text is on screen; null when it is not drawn */
  caretBox(pos: Pos): DOMRect | null {
    const at = domFromPos(this.root!, pos, this.upstream)
    if (!at) return null
    const r = document.createRange()
    r.setStart(at[0], at[1])
    const box = r.getClientRects()[0] ?? r.getBoundingClientRect()
    return box.height ? box : (at[0].nodeType === 1 ? (at[0] as Element) : at[0].parentElement!).getBoundingClientRect()
  }

  /**
   * A key that moves the caret: the start and the end of the document are gone to here (the browser has only the pages
   * drawn), as is the text of a page not drawn yet; else it is noted, for `keepIn`. True: the caret was moved.
   */
  private stepKey(e: KeyboardEvent, from: Sel | null): boolean {
    this.step = null
    const { host } = this
    if (!host.goTo || !from || e.altKey && !e.key.startsWith('Arrow')) return false
    const all = host.all?.()
    const extend = e.shiftKey
    const apple = isApple()
    const mod = e.ctrlKey || e.metaKey
    const up = e.key === 'Home' || e.key === 'ArrowUp'
    if (all && !e.altKey && mod && (e.key === 'Home' || e.key === 'End' || (apple && e.metaKey && !e.ctrlKey && (up || e.key === 'ArrowDown')))) {
      const f = up ? all.a : all.f
      host.goTo(extend ? { a: from.a, f } : caret(f))
      return true
    }
    // (Apple's text keys are the arrows by other names)
    const name = apple && e.ctrlKey && !e.metaKey ? { p: 'ArrowUp', n: 'ArrowDown', b: 'ArrowLeft', f: 'ArrowRight' }[keyOf(e)] ?? e.key : e.key
    const by = /^Arrow(Up|Down)$/.test(name) ? 'line' : /^Arrow(Left|Right)$/.test(name) ? 'char' : /^Page/.test(name) ? 'page' : null
    if (!by) return false
    let dir: 1 | -1 = /Down$|Right$/.test(name) ? 1 : -1
    const el = this.root && paraEl(this.root, from.f.pa, from.f.o)
    if (by === 'char' && el && name === e.key && getComputedStyle(el).direction === 'rtl') dir = dir > 0 ? -1 : 1
    this.step = { by, dir, extend, from }
    if (this.seen && !this.seen.isConnected) this.seen = null
    if (!extend && !collapsed(from)) return false
    // the text that follows is on a page not drawn: the browser would stay where it is
    const next = host.beyond?.(from.f.pa, dir)
    if (!el || next === undefined || paraEl(this.root!, next, dir > 0 ? 0 : plen(host.para(next)!.runs))) return false
    const end = { pa: from.f.pa, o: dir > 0 ? plen(host.para(from.f.pa)!.runs) : 0 }
    if (by !== 'line' ? from.f.o !== end.o : !sameLine(this.caretBox(from.f), this.caretBox(end))) return false
    const f = this.beyond({ ...this.step, by: by === 'page' ? 'char' : by }, null)
    this.step = null
    if (!f) return false
    host.goTo(extend ? { a: from.a, f } : caret(f))
    return true
  }

  /** the caret an edit asked for, which key presses go by until the view shows it (see `expected`) */
  expect(sel: Sel) {
    this.expected = sel
  }

  /** where the caret is going to be: the one an edit asked for, else the last known */
  get caret(): Sel | null {
    return this.expected ?? this.last
  }

  /** the selection a key press acts on */
  private live(): Sel | null {
    return this.commandSelection ?? this.override?.model ?? this.expected ?? this.sel()
  }

  /**
   * After the view was rebuilt: a caret whose paragraph was removed from the DOM (it moved to another page) sits on the
   * page element, outside every paragraph. Puts it back at the last known place.
   */
  repair(): boolean {
    const root = this.root
    const ov = this.override
    if (root && ov && !this.composing) {
      // a select-all the rebuilt pages no longer show: the nodes of its DOM range were replaced (pages cut again while a
      // long paste is laid out) and the browser left the selection collapsed, or shorter, somewhere in the text. It is
      // drawn again over the pages now shown, or a format right after it would go to that caret. Not when the reader
      // has pressed in the text or moved the caret since: that selection is theirs and takes the select-all's place
      // (onSelChange), as does one changed with no rebuild at all.
      const active = (root.getRootNode() as Document | ShadowRoot).activeElement
      const now = this.readSel()
      if (active !== root || this.acts !== ov.acts || (now && sameSel(now, ov.dom))) return false
      return this.selectAll()
    }
    const seen = this.seen
    if (!root || this.composing || this.override || !seen || seen.isConnected || !this.lastSel) return false
    const s = selPoints(root)
    if (!s?.anchorNode || !root.contains(s.anchorNode) || this.readSel()) return false
    this.seen = null
    return this.restore(this.lastSel, false)
  }

  /** current selection, falling back to the last known one (e.g. after focusing a toolbar control) */
  sel(): Sel | null {
    return this.commandSelection ?? this.override?.model ?? this.readSel() ?? this.lastSel
  }

  /** Keep a logical target for any focused host element, including keyboard-operated buttons and menus. */
  private activeHost(): Element | null {
    const root = this.root
    if (!root) return null
    let active = root.ownerDocument.activeElement
    while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement
    if (!active || root.contains(active)) return null
    // A focusable page wrapper is background, including ancestors outside a web component's shadow root.
    let scope: Node = root
    for (;;) {
      if (active.contains(scope)) return null
      const tree = scope.getRootNode()
      if (!(tree instanceof ShadowRoot)) return active
      scope = tree.host
    }
  }

  /** Use the exact published logical target for one command, without affecting later undo/navigation. */
  withFormatSelection(sel: Sel, apply: () => void) {
    this.commandSelection = sel
    this.formatting = true
    this.lastSel = sel
    try { apply() } finally {
      this.commandSelection = null
      this.formatting = false
    }
  }

  formatSelection(): Sel | null {
    // a select-all covers the whole document, though only the rendered paragraphs are selected in the DOM (and lastSel)
    const sel = this.activeHost() ? (this.override?.model ?? (this.formatTarget && this.lastSel)) : (this.override?.model ?? this.readSel())
    return sel && this.host.para(sel.a.pa) && this.host.para(sel.f.pa) ? sel : null
  }

  /**
   * Selects the whole document. The browser's own select-all is useless here: the editing host holds
   * non-editable parts (headers, read-only paragraphs) and Chromium empties a selection that crosses them;
   * pages are also virtualized, so the DOM only ever holds a part of the document. (Not so in a host without `all`:
   * its text is drawn whole.)
   */
  selectAll(): boolean {
    const root = this.root
    if (root && !this.host.all) {
      getSel(root)?.selectAllChildren(root)
      this.whole = this.readSel()
      return true
    }
    const all = this.host.all?.()
    if (!root || !all) return false
    const paras = Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).filter((el) => {
      const ro = el.closest('[contenteditable="false"]')
      return this.host.para(el.dataset.pa!) && !(ro && root.contains(ro))
    })
    const first = paras[0]
    const last = paras[paras.length - 1]
    // (the first and last elements may be parts of paragraphs split across pages: what they show)
    const dom: Sel = first && last ? { a: { pa: first.dataset.pa!, o: partOf(first)[0] }, f: { pa: last.dataset.pa!, o: Math.min(partOf(last)[1], plen(this.host.para(last.dataset.pa!)!.runs)) } } : all
    this.restore(dom)
    this.override = { model: all, dom: this.readSel() ?? dom, acts: this.acts }
    this.host.moved?.(null)
    this.host.onSelection?.(all)
    return true
  }

  /** a select-all is held: the selection is the whole document, though the DOM holds only the pages shown */
  get selectingAll(): boolean {
    if (this.override) return true
    const now = this.whole && this.sel()
    return !!now && sameSel(now, this.whole!)
  }

  /** after the document changed under a held select-all (a collaborator's edit): it is the whole document as it is now */
  renewSelectAll(): Sel | null {
    const all = this.host.all?.()
    if (!this.override || !all) return null
    this.override = { ...this.override, model: all }
    return all
  }

  /**
   * The paragraphs holding the selection were laid out again (a page now ends elsewhere in them): when the DOM
   * selection no longer shows the model's, it is put back.
   */
  reflow(): boolean {
    const want = this.expected ?? this.last
    // Replacing the DOM selection can focus the editor. Keep the host's focus when wrapping changes.
    if (!this.focused || this.composing || this.override || !want) return false
    const now = this.readSel()
    if (now && sameSel(now, want)) return false
    // a selection in other paragraphs is a new one (its change is not read yet), not the model's moved by the cut
    if (now && (now.a.pa !== want.a.pa || now.f.pa !== want.f.pa)) return false
    return this.restore(want, false)
  }

  /** Applies a model selection to the DOM; false when its paragraph isn't rendered. */
  restore(sel: Sel | null, focus: boolean | 'preserve' = this.formatting ? 'preserve' : true): boolean {
    const root = this.root
    if (!root || !sel) return false
    const active = (root.getRootNode() as Document | ShadowRoot).activeElement
    if (focus === 'preserve' && active !== root && !root.contains(active)) {
      this.lastSel = sel
      return true
    }
    // putting back the selection a select-all holds keeps the select-all: an edit the worker reports after the
    // select-all rebuilds its paragraph, and the view then restores the selection around it
    const ov = this.override
    const held = ov && (sameSel(sel, ov.dom) || sameSel(sel, ov.model)) ? ov : null
    if (held) sel = held.dom
    this.override = null
    const up = this.upstream && collapsed(sel)
    const a = domFromPos(root, sel.a, up)
    const f = domFromPos(root, sel.f, up)
    if (!a || !f) {
      if (held) {
        this.override = held
        return true
      }
      // not in the DOM (its page is not shown): the DOM caret is somewhere else, and key presses go by this one
      this.last = sel
      this.expected = sel
      return false
    }
    if (focus === true && active !== root && !root.contains(active)) root.focus({ preventScroll: true })
    const s = getSel(root)
    try {
      s?.setBaseAndExtent(a[0], a[1], f[0], f[1])
    } catch {
      /* node vanished */
    }
    if (this.back && sameSel(sel, this.back)) this.whole = this.readSel()
    this.back = null
    this.lastSel = sel
    this.expected = null
    this.formatTarget = held ? held.model : sel
    this.override = held
    return true
  }

  private rangeSel(r: StaticRange | Range | undefined): Sel | null {
    if (!r || !this.root) return null
    const a = posFromDom(this.root, r.startContainer, r.startOffset)
    const f = posFromDom(this.root, r.endContainer, r.endOffset)
    return a && f ? { a, f } : null
  }

  private onBeforeInput = (e: InputEvent) => {
    const t = e.inputType
    // (the browser tells of a selection a moment after it made it)
    this.keepIn()
    if (this.composing || t === 'insertCompositionText') return
    if (t === 'deleteCompositionText' || t === 'insertFromComposition') {
      if (e.cancelable) e.preventDefault()
      if (t === 'insertFromComposition' && e.data && e.data !== this.justComposed) {
        const sel = this.live()
        if (sel) opInsert(this.host, sel, e.data, { remount: true })
      }
      this.justComposed = ''
      return
    }
    e.preventDefault()
    const target = this.rangeSel(e.getTargetRanges?.()[0])
    const sel = this.live()
    if (!sel) return
    const h = this.host
    switch (t) {
      case 'insertText':
      case 'insertReplacementText': {
        const text = e.data ?? e.dataTransfer?.getData('text/plain') ?? ''
        opInsert(h, t === 'insertReplacementText' && target ? target : sel, text)
        break
      }
      case 'insertParagraph':
        opEnter(h, sel)
        break
      case 'insertLineBreak':
        opInsert(h, sel, '\n', { label: 'linebreak' })
        break
      case 'insertFromPaste':
      case 'insertFromDrop':
      case 'insertFromYank': {
        if (e.dataTransfer && h.pasteRich?.(t === 'insertFromDrop' && target ? target : sel, e.dataTransfer)) break
        const text = e.dataTransfer?.getData('text/plain') ?? e.data ?? ''
        if (text) opInsert(h, sel, text)
        break
      }
      case 'deleteContentBackward':
        opBackspace(h, sel)
        break
      case 'deleteWordBackward':
        opBackspace(h, sel, true)
        break
      case 'deleteContentForward':
        opDeleteForward(h, sel)
        break
      case 'deleteWordForward':
        opDeleteForward(h, sel, true)
        break
      case 'deleteSoftLineBackward':
      case 'deleteHardLineBackward':
      case 'deleteSoftLineForward':
      case 'deleteHardLineForward':
      case 'deleteByCut':
      case 'deleteByDrag':
      case 'deleteContent':
      case 'deleteEntireSoftLine':
        if (!collapsed(sel)) opDelete(h, sel)
        else if (target && !collapsed(target)) opDelete(h, target)
        break
      case 'historyUndo':
        h.undo()
        break
      case 'historyRedo':
        h.redo()
        break
      case 'formatBold':
        h.toggle?.('b')
        break
      case 'formatItalic':
        h.toggle?.('i')
        break
      case 'formatUnderline':
        h.toggle?.('u')
        break
    }
  }

  private onCompStart = () => {
    this.keepIn()
    const sel = this.live()
    this.composing = sel
    this.putBack = this.setAside(sel)
  }

  /**
   * An input method replaces the DOM selection by deleting it. Across paragraphs that takes out or moves elements React
   * put there, and the next render throws; where the model refuses the edit (from one table cell to another), it leaves
   * the page showing what the document does not hold. So before the input method writes (`compositionstart` cannot be
   * cancelled, but the browser reads the selection after it) the DOM selection is collapsed into one paragraph, and the
   * model keeps its own: the composed text goes over that at the end, exactly as a typed character does (one undo step,
   * tracked changes, what is refused).
   *
   * Decided by the DOM selection alone, which is what the browser deletes: the model's can be another (an end in a page
   * margin is no position of the model; a selection not followed yet). Only a range within one paragraph element is
   * left to the browser, so that the old text goes at once there. Null: nothing was done.
   */
  private setAside(sel: Sel | null): (() => void) | null {
    const root = this.root
    const points = root && selPoints(root)
    if (!root || !points) return null
    const { anchorNode: a, anchorOffset: ao, focusNode: f, focusOffset: fo } = points
    if (!a || !f || (a === f && ao === fo) || !(root.contains(a) || root.contains(f))) return null
    const from = paraOf(a)
    if (from && from === paraOf(f)) return null
    const range = document.createRange()
    range.setStart(a, ao)
    range.setEnd(f, fo)
    // (selected backwards: setting an end before the start collapses the range there)
    if (range.collapsed) range.setEnd(a, ao)
    /** the paragraph the DOM selection is a caret in, when it is one the input method can write in */
    const caretIn = () => {
      const now = selPoints(root)
      const el = now && now.anchorNode === now.focusNode && now.anchorOffset === now.focusOffset ? paraOf(now.anchorNode) : null
      return el && root.contains(el) && el.isContentEditable ? el : null
    }
    const held = this.override
    // where the model's selection starts, so that the composed text shows where it goes
    if (sel) this.restore(caret(ordered(this.host, sel)[0]), false)
    let at = caretIn()
    if (!at) {
      // that place is not drawn, or takes no text: the first paragraph the DOM range reaches
      const el = Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).find((p) => p.isContentEditable && range.intersectsNode(p))
      const inside = !!el && el.contains(range.startContainer)
      if (el) getSel(root)?.collapse(inside ? range.startContainer : el, inside ? range.startOffset : 0)
      at = caretIn()
    }
    // none: the range is taken away, so that at least nothing is deleted across paragraphs (the browser may still give
    // the composition a caret of its own)
    if (!at) getSel(root)?.removeAllRanges()
    const undom = at && keepDom(at)
    return () => {
      undom?.()
      this.override = held
      // (also what the edit goes by as the selection before it, which an undo selects again)
      if (sel) this.restore(sel, 'preserve')
    }
  }

  private onCompEnd = (e: CompositionEvent) => {
    const sel = this.composing
    this.composing = null
    this.putBack?.()
    this.putBack = null
    if (!sel) return
    this.justComposed = e.data ?? ''
    // always rebuild the paragraph: the IME mutated its DOM
    if (e.data) opInsert(this.host, sel, e.data, { remount: true })
    else opInsert(this.host, sel, '', { remount: true })
    setTimeout(() => (this.justComposed = ''), 0)
    this.host.composed?.()
  }

  private onKeyDown = (e: KeyboardEvent) => {
    this.keepIn()
    if (!MODIFIER_KEYS.has(e.key)) this.press = null
    this.keyDown(e)
    // a key left to the browser may move the caret by itself (an arrow, a key the IME takes, Ctrl+E on a Mac): that is
    // the reader's doing. Not one that only holds a modifier, nor a command handled here (Ctrl+B leaves the selection
    // where it is; what changes it says so through `restore`).
    if (!MODIFIER_KEYS.has(e.key) && !e.defaultPrevented) this.acts++
  }

  private keyDown(e: KeyboardEvent) {
    if (e.isComposing || this.composing) return
    const k = keyOf(e)
    if (this.host.shortcut?.(e)) {
      e.preventDefault()
      return
    }
    if (cmd(e) && !e.altKey) {
      if (k === 'z') {
        e.preventDefault()
        if (e.shiftKey) this.host.redo()
        else this.host.undo()
        return
      }
      if (k === 'y') {
        e.preventDefault()
        this.host.redo()
        return
      }
      if (k === 'a' && !e.shiftKey) {
        if (this.selectAll()) e.preventDefault()
        return
      }
      if (k === 'b' || k === 'i' || k === 'u') {
        e.preventDefault()
        this.host.toggle?.(k)
        return
      }
    }
    // Apple's text keys (Ctrl+A, E: the start and end of the line; F, B, N, P: as the arrows) are left to the browser,
    // which moves the caret: what is typed next goes where it shows it, not where an edit not drawn yet left it
    const text = isApple() && e.ctrlKey && !e.metaKey && !e.altKey && 'aefbnp'.includes(k)
    if (text) this.expected = null
    // a modified arrow or Tab is not the plain key
    const mod = e.metaKey || e.ctrlKey
    // (where the caret is going to be, not where the view still shows it: the letter typed before may not be drawn yet)
    const due = this.expected
    const at = NAV.has(e.key) || text ? this.live() : null
    if (NAV.has(e.key)) this.expected = null
    if (this.stepKey(e, at)) return e.preventDefault()
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !mod && !e.altKey) this.pastEmpty(e.key === 'ArrowRight', e.shiftKey)
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !mod && !e.altKey && this.crossPart(e.key === 'ArrowRight' ? 1 : -1, e.shiftKey, due)) {
      e.preventDefault()
      return
    }
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !mod && !e.shiftKey && !e.altKey) {
      if (at && collapsed(at) && this.host.arrow?.(at, e.key === 'ArrowRight' ? 1 : -1)) e.preventDefault()
      return
    }
    if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && !mod && !e.shiftKey && !e.altKey) {
      if (at && collapsed(at) && this.host.arrowLine?.(at, e.key === 'ArrowDown' ? 1 : -1)) e.preventDefault()
      return
    }
    if (e.key === 'Tab' && !mod) {
      e.preventDefault()
      const sel = this.live()
      if (!sel) return
      if (!this.host.tab?.(sel, e.shiftKey) && !e.shiftKey) opInsert(this.host, sel, '\t')
    }
  }

  /**
   * An empty line holds a character of no width, and the browser stops the caret on both sides of it: an arrow goes on
   * from its far side, or the first press would show nothing. The end of the text before the empty line a line break
   * leaves is in that line too (a selection taken over the break ends there).
   */
  private pastEmpty(right: boolean, extend: boolean) {
    const root = this.root
    const s = root && selPoints(root)
    const at = s?.focusNode
    if (!root || !s || at?.nodeType !== 3 || !root.contains(at)) return
    let span = at.parentElement!
    if (!span.hasAttribute('data-empty')) {
      const run = span.closest('[data-o]')
      let end: Node | null = run
      while (end?.lastChild) end = end.lastChild
      // (a run may be drawn in several pieces, as code is: the last of them)
      const next = at === end && s.focusOffset === (at as Text).length ? run?.nextElementSibling : null
      if (!next?.hasAttribute('data-empty')) return
      span = next as HTMLElement
    }
    const line = span.firstChild!
    const o = right !== (getComputedStyle(span).direction === 'rtl') ? 1 : 0
    if ((at === line && s.focusOffset === o) || (!extend && (s.anchorNode !== at || s.anchorOffset !== s.focusOffset))) return
    if (extend) getSel(root)?.extend(line, o)
    else getSel(root)?.collapse(line, o)
  }

  /**
   * ArrowRight at the end of a part of a paragraph split across pages, ArrowLeft at the start of one: the browser would
   * move to the other part at the same offset (the caret seems stuck). The caret moves one character into it instead,
   * as over the end of a line. `extend`: Shift, the selection grows. `due`: the caret of an edit still to be drawn; while
   * the DOM caret is another, no move is reckoned from it.
   */
  private crossPart(dir: 1 | -1, extend: boolean, due: Sel | null): boolean {
    const root = this.root
    const s = root && selPoints(root)
    const el = s?.focusNode && (s.focusNode.nodeType === 1 ? (s.focusNode as Element) : s.focusNode.parentElement)?.closest<HTMLElement>('[data-pa]')
    if (!root || !el || !root.contains(el) || (el.dataset.from === undefined && el.dataset.to === undefined)) return false
    const sel = this.readSel()
    const p = sel && this.host.para(sel.f.pa)
    if (!sel || !p || (!extend && !collapsed(sel)) || (due && !sameSel(sel, due))) return false
    const [from, to] = partOf(el)
    const text = runsText(p.runs)
    let o: number
    if (dir === 1 && to !== Infinity && sel.f.o >= to) o = nextBoundary(text, to)
    else if (dir === -1 && from > 0 && sel.f.o <= from) o = prevBoundary(text, from)
    else return false
    const f = { pa: sel.f.pa, o }
    const next = extend ? { a: sel.a, f } : caret(f)
    if (!this.restore(next)) return false
    this.host.moved?.(next)
    // shown: the view scrolls to it (the browser does that for the caret it moves itself)
    const n = getSel(root)?.focusNode
    const r = n && document.createRange()
    if (r && n) {
      r.setStart(n, getSel(root)!.focusOffset)
      const box = r.getBoundingClientRect()
      let sc = root.parentElement
      while (sc && !/(auto|scroll)/.test(getComputedStyle(sc).overflowY)) sc = sc.parentElement
      const view = sc?.getBoundingClientRect()
      if (sc && view && box.height) {
        if (box.bottom > view.bottom - 8) sc.scrollTop += box.bottom - view.bottom + 48
        else if (box.top < view.top + 8) sc.scrollTop -= view.top - box.top + 48
      }
    }
    return true
  }

  /** a click moves the caret: what an edit asked for no longer holds */
  /** when the mouse was last pressed in the text (ms) */
  private pressed = -1e9

  private onMouseDown = (e?: MouseEvent) => {
    // (not the press that opens a menu over the selection)
    if (!e?.button) this.whole = null
    this.acts++
    this.expected = null
    this.pressed = performance.now()
    if (!e || !this.host.goTo) return
    const t = e.target as Element
    const area = !!t.closest('.de-hf-zone')
    const at: [number, number] = [e.clientX, e.clientY]
    // (Shift: the selection grows from where it began)
    const base = !e.button && !e.shiftKey && (area || !paraOf(t)) ? placeBeside(this.root!, ...at, this.takes)?.pos : undefined
    // (beside the page itself, or between two: a drag from there selects nothing that a letter would replace, as before)
    const off = !e.button && !e.shiftKey && !t.closest('.de-page')
    // (in a header or footer the browser leaves the selection where it was: that says nothing of the press)
    const press = { to: at, base, clicks: e.detail, fresh: !area, off }
    this.press = press
    if (this.seen && !this.seen.isConnected) this.seen = null
    if (!area || e.button) return
    const from = e.shiftKey ? this.live()?.a : base
    // the browser leaves the selection as it is on a press in the header or the footer
    setTimeout(() => {
      const end = this.press === press && !e.defaultPrevented && this.root && !this.activeHost() && placeBeside(this.root, ...press.to, this.takes)
      if (end) this.put(from ?? end.pos, end)
    })
  }

  private onPressAnywhere = () => {
    this.step = null
    this.press = null
  }

  /** the selection is dragged on: an end that is beside the text is put in it before the browser draws that */
  private onMouseMove = (e: MouseEvent) => {
    if (!this.press || !this.held) return
    this.press.to = [e.clientX, e.clientY]
    requestAnimationFrame(() => this.held && this.keepIn())
  }

  /**
   * The browser's own select-all (the selection menu of a phone, Edit > Select All), which no key press tells of.
   * Chromium and WebKit announce it on the editing root itself; a selection made with the keys starts at the node the
   * caret is in, and one dragged from beside the pages has the pointer down. Left to the browser it ends on a page
   * element, or nowhere when the page has a header (see `selectAll`), and an edit then went to the caret before it.
   */
  private onSelectStart = (e: Event) => {
    if (e.target !== this.root || this.held || this.composing) return
    if (this.selectAll()) e.preventDefault()
  }

  /**
   * The focus is back in the text without a place for the caret: it was in a field of a dialog (which took the
   * selection with it), or a script gave it back. The caret returns to where it last was, so that what is typed next
   * lands there. Not when a press of the mouse brings the focus: the caret goes where it was pressed.
   */
  private onFocus = () => {
    if (performance.now() - this.pressed < 100 || this.composing || this.override || !this.lastSel || this.readSel()) return
    this.restore(this.lastSel, false)
  }

  private onDragStart = (e: DragEvent) => {
    const sel = this.live()
    if (sel && e.dataTransfer) this.host.drag?.(sel, e.dataTransfer)
  }

  private onCopy = (e: ClipboardEvent) => {
    const sel = this.live()
    if (!e.clipboardData || !sel || collapsed(sel)) return
    if (this.host.copy?.(sel, e.clipboardData, e.type === 'cut')) e.preventDefault()
  }

  private onSelChange = () => {
    this.keepIn()
    // (at once, not in the frame: moved away and back to the same ends, a select-all is not one again)
    const at = this.whole && this.readSel()
    if (at && !sameSel(at, this.whole!)) this.whole = null
    if (this.raf) return
    this.raf = requestAnimationFrame(() => {
      this.raf = 0
      const dom = this.readSel()
      const control = this.activeHost()
      const ov = this.override
      const active = (this.root?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement
      // select all stays until the selection moves somewhere else (losing it to a re-render keeps it, like lastSel)
      if (ov && ((control && !!this.formatTarget) || (dom ? sameSel(dom, ov.dom) : this.root === active))) {
        this.formatTarget = ov.model
        this.host.onSelection?.(ov.model)
        return
      }
      this.override = null
      const s = control ? this.formatSelection() : dom
      if (s && this.expected && sameSel(s, this.expected)) this.expected = null
      if (s && !this.expected) this.lastSel = s
      this.formatTarget = this.expected ?? s
      // (an input method moves the caret with what it composes, which is put in only at its end)
      if (!this.composing) caretAt(this.host, this.expected ?? s)
      this.host.onSelection?.(this.expected ?? s)
    })
  }
}
