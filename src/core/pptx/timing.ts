/**
 * The animations of a slide (`p:timing`) as what belongs to shapes: the part of it that goes with shapes that are
 * copied, how it is put on the slide they are pasted or duplicated on, and the numbers of the paragraphs it names,
 * which follow the paragraphs of a text that is edited.
 *
 *   tnLst > par > cTn (root) > childTnLst > seq (main: on clicks) | seq (on a click of a shape) | video | audio
 *   seq > cTn > childTnLst > par (a click) > cTn > childTnLst > par (starts together) > cTn > childTnLst > par (effect)
 *
 * (`bldLst` says of each animated shape how its text is built up.)
 */
import { clone, el, getAttr, isNode, kidOf, kidsOf, local, prefixOf, rootEl, serialize, setAttr, type RChild, type RNode } from '../raw'
import { builds, each, keepSequences } from './prune'
import type { IdMap } from './joins'

const elements = (n: RNode | undefined): RNode[] => (n ? n.c.filter(isNode) : [])

/** `n`, or for an `mc:AlternateContent` what its choice holds */
function chosen(n: RNode): RNode {
  return local(n.q) === 'AlternateContent' ? (elements(kidOf(n, 'Choice'))[0] ?? n) : n
}

/** the `p:timing` of a slide (also one written for newer readers only) */
export function timingOf(nodes: RChild[]): RNode | undefined {
  for (const c of elements(rootEl(nodes))) if (local(chosen(c).q) === 'timing') return chosen(c)
  return undefined
}

/** the shapes `x` and what is below it aim at */
export function aims(x: RNode | undefined, out = new Set<number>()): Set<number> {
  if (x) each(x, (n) => getAttr(n, 'spid') !== undefined && out.add(Number(getAttr(n, 'spid'))))
  return out
}

const childList = (par: RNode | undefined) => kidOf(kidOf(par, 'cTn'), 'childTnLst')
/** the list the sequences and media of a slide are in */
const rootList = (timing: RNode) => childList(kidOf(kidOf(timing, 'tnLst'), 'par'))
const nodeType = (n: RNode | undefined) => getAttr(kidOf(n, 'cTn') ?? { q: '', a: '', c: [], self: true }, 'nodeType')
const isMain = (n: RNode) => local(chosen(n).q) === 'seq' && nodeType(chosen(n)) === 'mainSeq'

/**
 * What of `timing` is wholly of the shapes `ids`: their effects with the clicks they come on, what a click on one of
 * them starts among them, the playing of their media and their build entries. `left`: how many effects of theirs
 * also need another shape, and are not in it.
 */
export function animationsOf(timing: RNode | undefined, ids: ReadonlySet<number>): { timing?: RNode; left: number } {
  if (!timing) return { left: 0 }
  const copy = clone(timing)
  const settle = keepSequences(copy)
  let left = 0
  const all = (s: Set<number>) => s.size > 0 && [...s].every((i) => ids.has(i))
  const some = (s: Set<number>) => [...s].some((i) => ids.has(i))
  const effects = (x: RNode) => {
    let n = 0
    each(x, (c) => void (getAttr(c, 'presetID') !== undefined && n++))
    return n || 1
  }
  const whole = (x: RNode) => {
    const at = aims(x)
    if (all(at)) return true
    if (some(at)) left += effects(x)
    return false
  }
  // the steps of the main sequence: a click, what starts together in it, an effect
  const filter = (list: RNode, depth: number): boolean => {
    list.c = list.c.filter((c) => {
      if (!isNode(c)) return true
      if (depth < 2 && local(c.q) === 'par' && childList(c)) return filter(childList(c)!, depth + 1)
      return whole(c)
    })
    return list.c.some(isNode)
  }
  const top = rootList(copy)
  if (top) {
    top.c = top.c.filter((c) => {
      if (!isNode(c)) return true
      if (isMain(c)) return !!childList(chosen(c)) && filter(childList(chosen(c))!, 0)
      return whole(c)
    })
  }
  settle()
  const built = builds(copy)
  const bld = kidOf(copy, 'bldLst')
  if (bld) bld.c = bld.c.filter((c) => isNode(c) && ids.has(Number(getAttr(c, 'spid'))) && built.has(`${getAttr(c, 'spid')}:${getAttr(c, 'grpId')}`))
  copy.c = copy.c.filter((c) => !isNode(c) || local(c.q) === 'tnLst' || (c === bld && bld.c.length > 0))
  return { ...(elements(top).length ? { timing: copy } : {}), left }
}

/** all that `timing` says of the shapes `ids`, as text: to tell whether it says it still */
export function saidOf(timing: RNode | undefined, ids: ReadonlySet<number>): string {
  if (!timing) return ''
  const out: string[] = []
  const has = (x: RNode) => [...aims(x)].some((i) => ids.has(i))
  const look = (list: RNode | undefined, depth: number) => {
    for (const c of elements(list)) {
      if (depth < 2 && local(c.q) === 'par' && childList(c)) look(childList(c), depth + 1)
      else if (has(c)) out.push(serialize([c]))
    }
  }
  for (const c of elements(rootList(timing))) {
    if (isMain(c)) look(childList(chosen(c)), 0)
    else if (has(c)) out.push(serialize([c]))
  }
  for (const c of elements(kidOf(timing, 'bldLst'))) if (ids.has(Number(getAttr(c, 'spid')))) out.push(serialize([c]))
  return out.join('')
}

/** every reference of `timing` to a shape of `now`, to the shape's new id */
export function retarget(timing: RNode, now: IdMap) {
  each(timing, (n) => {
    const to = getAttr(n, 'spid') === undefined ? undefined : now.get(Number(getAttr(n, 'spid')))
    if (to !== undefined) setAttr(n, 'spid', String(to))
  })
}

/** puts `timing` on a slide that has none, after what comes before it in the schema */
export function placeTiming(nodes: RChild[], timing: RNode) {
  const root = rootEl(nodes)!
  const ext = root.c.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
  root.c.splice(ext < 0 ? root.c.length : ext, 0, timing)
  root.self = false
}

/** the slide's `p:timing`, made where it has none */
function ensureTiming(nodes: RChild[]): RNode {
  const found = timingOf(nodes)
  if (found) return found
  const timing = el(prefixOf(rootEl(nodes)!.q) + 'timing')
  placeTiming(nodes, timing)
  return timing
}

/** the child `name` of `n`, made at the end of it (or at its start) where there is none */
function ensure(n: RNode, name: string, attrs: Record<string, string> = {}, first = false): RNode {
  let c = kidOf(n, name)
  if (!c) {
    c = el(prefixOf(n.q) + name, attrs)
    if (first) n.c.unshift(c)
    else n.c.push(c)
    n.self = false
  }
  return c
}

const add = (n: RNode, ...c: RNode[]) => {
  n.c.push(...c)
  n.self = false
}

/**
 * Puts `carried` (see `animationsOf`), with its references to shapes already to the shapes there, at the end of the
 * slide's animations: its clicks after the slide's, and what starts on the click of a shape and the media beside them.
 */
export function addAnimations(nodes: RChild[], carried: RNode) {
  const timing = ensureTiming(nodes)
  const P = prefixOf(timing.q)
  const tnLst = ensure(timing, 'tnLst', {}, true)
  const rootPar = ensure(tnLst, 'par')
  const rootTn = ensure(rootPar, 'cTn', { id: '1', dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' })
  const top = ensure(rootTn, 'childTnLst')

  let max = 1
  each(timing, (n) => void (local(n.q) === 'cTn' && (max = Math.max(max, Number(getAttr(n, 'id')) || 0))))
  // the time nodes that come get numbers of their own, by which one of them may name another
  const renamed = new Map<string, string>()
  const number = (x: RNode) =>
    each(x, (n) => {
      if (local(n.q) !== 'cTn') return
      const was = getAttr(n, 'id')
      setAttr(n, 'id', String(++max))
      if (was !== undefined) renamed.set(was, String(max))
    })
  const came: RNode[] = []

  for (const c of elements(rootList(carried))) {
    if (!isMain(c)) {
      number(c)
      came.push(c)
      add(top, c)
      continue
    }
    const from = chosen(c)
    let main = elements(top).find(isMain)
    const fresh = !main || !elements(childList(chosen(main))).length
    if (!main) {
      main = el(P + 'seq', { concurrent: '1', nextAc: 'seek' })
      const slide = (name: string, evt: string) => el(P + name, {}, [el(P + 'cond', { evt, delay: '0' }, [el(P + 'tgtEl', {}, [el(P + 'sldTgt')])])])
      add(main, el(P + 'cTn', { id: String(++max), dur: 'indefinite', nodeType: 'mainSeq' }), slide('prevCondLst', 'onPrev'), slide('nextCondLst', 'onNext'))
      top.c.unshift(main)
      top.self = false
    }
    const mainTn = ensure(chosen(main), 'cTn', { dur: 'indefinite', nodeType: 'mainSeq' })
    // (a step that starts by itself names the sequence it starts with)
    const was = getAttr(kidOf(from, 'cTn')!, 'id')
    if (was !== undefined) renamed.set(was, getAttr(mainTn, 'id') ?? was)
    const steps = elements(childList(from))
    steps.forEach((step, i) => {
      number(step)
      // after other clicks there is no start of the slide to begin on: it comes on a click
      if (i === 0 && !fresh) onClick(step)
      came.push(step)
    })
    add(ensure(mainTn, 'childTnLst'), ...steps)
  }
  for (const x of came) {
    each(x, (n) => {
      const to = local(n.q) === 'tn' ? renamed.get(getAttr(n, 'val') ?? '') : undefined
      if (to !== undefined) setAttr(n, 'val', to)
    })
  }
  const bld = elements(kidOf(carried, 'bldLst'))
  if (bld.length) {
    let list = kidOf(timing, 'bldLst')
    if (!list) {
      list = el(P + 'bldLst')
      timing.c.splice(timing.c.indexOf(tnLst) + 1, 0, list)
    }
    add(list, ...bld)
  }
}

/** makes the click step `step` one that waits for its click */
function onClick(step: RNode) {
  const par = chosen(step)
  const start = kidOf(kidOf(par, 'cTn'), 'stCondLst')
  if (start) start.c = start.c.filter((c) => !(isNode(c) && getAttr(c, 'evt') === 'onBegin'))
  let first: RNode | undefined
  each(par, (n) => void (!first && /^(clickEffect|withEffect|afterEffect)$/.test(getAttr(n, 'nodeType') ?? '') && (first = n)))
  if (first) setAttr(first, 'nodeType', 'clickEffect')
}

// ---------------------------------------------------------------- paragraphs

/** what each paragraph of `shape` says, to tell which of them an edit left, added or took away */
export function paragraphsOf(shape: RNode): string[] {
  return kidsOf(kidOf(shape, 'txBody'), 'p').map((p) => {
    let text = ''
    each(p, (n) => {
      if (local(n.q) === 't') text += n.c.filter((c) => typeof c === 'string').join('')
      else if (local(n.q) === 'br') text += '\n'
    })
    return text
  })
}

/** by old paragraph number its new one (undefined: it is gone), where `now` paragraphs took the place of `was` */
function movedTo(was: string[], now: string[]): (number | undefined)[] {
  let lead = 0
  while (lead < was.length && lead < now.length && was[lead] === now[lead]) lead++
  let tail = 0
  while (tail < was.length - lead && tail < now.length - lead && was[was.length - 1 - tail] === now[now.length - 1 - tail]) tail++
  const between = now.length - lead - tail
  return was.map((_, i) => {
    if (i < lead) return i
    if (i >= was.length - tail) return i + now.length - was.length
    return i - lead < between ? i : undefined
  })
}

/** the paragraphs an effect is of, when it is of paragraphs of the shape `sid` and of nothing else */
function rangesOf(effect: RNode, sid: number): RNode[] | undefined {
  const out: RNode[] = []
  let other = false
  each(effect, (n) => {
    if (local(n.q) !== 'spTgt') return
    const rg = kidOf(kidOf(n, 'txEl'), 'pRg')
    if (Number(getAttr(n, 'spid')) === sid && rg) out.push(rg)
    else other = true
  })
  return other || !out.length ? undefined : out
}

/**
 * The text of shape `sid` went from the paragraphs `was` to `now`: the effects on them follow. Those of a paragraph
 * that is gone go; a new one in a text that comes on paragraph by paragraph gets those of the paragraph before it
 * (at the start, of the one after it), as a step of its own where that one is.
 */
export function retime(nodes: RChild[], sid: number, was: string[], now: string[]) {
  const timing = timingOf(nodes)
  if (!timing || was.length === now.length) return
  let named = false
  each(timing, (n) => void (named ||= local(n.q) === 'pRg'))
  if (!named) return
  const to = movedTo(was, now)
  const settle = keepSequences(timing)
  // the effects by the paragraphs they are of, then their numbers as they are now
  const gone = new Set<RNode>()
  const tops = elements(rootList(timing)).flatMap((c) => (local(chosen(c).q) === 'seq' ? [childList(chosen(c))!].filter(Boolean) : []))
  const lists: RNode[] = []
  const find = (list: RNode, depth: number) => {
    lists.push(list)
    if (depth < 2) for (const c of elements(list)) if (local(c.q) === 'par' && childList(c)) find(childList(c)!, depth + 1)
  }
  for (const t of tops) find(t, 0)
  each(timing, (n) => {
    if (local(n.q) !== 'spTgt' || Number(getAttr(n, 'spid')) !== sid) return
    const rg = kidOf(kidOf(n, 'txEl'), 'pRg')
    if (!rg) return
    const st = Number(getAttr(rg, 'st'))
    const end = Number(getAttr(rg, 'end'))
    const kept = []
    for (let i = st; i <= end && i < to.length; i++) if (to[i] !== undefined) kept.push(to[i]!)
    if (!kept.length) return void gone.add(rg)
    setAttr(rg, 'st', String(kept[0]))
    setAttr(rg, 'end', String(kept[kept.length - 1]))
  })
  const lost = (effect: RNode) => {
    const at = rangesOf(effect, sid)
    return !!at && at.every((r) => gone.has(r))
  }
  const prune = (list: RNode, depth: number): boolean => {
    let cut = false
    list.c = list.c.filter((c) => {
      if (!isNode(c)) return true
      const inner = depth < 2 && local(c.q) === 'par' ? childList(c) : undefined
      const drop = inner ? prune(inner, depth + 1) && !inner.c.some(isNode) : lost(c)
      cut ||= drop || (!!inner && gone.size > 0)
      return !drop
    })
    return cut
  }
  if (gone.size) for (const t of tops) prune(t, 0)

  const byPara = kidsOf(kidOf(timing, 'bldLst'), 'bldP').some((b) => Number(getAttr(b, 'spid')) === sid && getAttr(b, 'build') === 'p')
  if (byPara) {
    const had = new Set(to.filter((i) => i !== undefined))
    let max = 1
    each(timing, (n) => void (local(n.q) === 'cTn' && (max = Math.max(max, Number(getAttr(n, 'id')) || 0))))
    const fresh = (x: RNode) => {
      const copy = clone(x)
      each(copy, (n) => void (local(n.q) === 'cTn' && setAttr(n, 'id', String(++max))))
      return copy
    }
    for (const t of tops) copyFor(t, sid, now.length, had, fresh)
  }
  settle()
}

/** `par` (a click, or what starts together in it) holding `only` in place of all it holds */
function holding(par: RNode, only: RNode): RNode {
  const tn = kidOf(par, 'cTn')!
  const list = kidOf(tn, 'childTnLst')!
  const swap = (n: RNode, of: RNode, to: RNode) => ({ ...n, c: n.c.map((c) => (c === of ? to : c)) })
  return swap(par, tn, swap(tn, list, { ...list, c: [only] }))
}

/** a step like `click` with `effect` alone in a group like `group`, its time nodes numbered anew */
function stepOf(click: RNode, group: RNode, effect: RNode, fresh: (x: RNode) => RNode): { click: RNode; group: RNode } {
  const g = fresh(holding(group, el('held')))
  childList(g)!.c = [effect]
  const made = fresh(holding(click, el('held')))
  childList(made)!.c = [g]
  return { click: made, group: g }
}

/**
 * Gives each paragraph of shape `sid` that is new (none of `had`, of `count`) what the sequence steps `steps` give the
 * paragraph next to it.
 */
function copyFor(steps: RNode, sid: number, count: number, had: ReadonlySet<number>, fresh: (x: RNode) => RNode) {
  interface Found { click: RNode; group: RNode; effect: RNode }
  // the effects of one paragraph each, looked up once: a long list may get many new lines at a time
  const byPara = new Map<number, Found[]>()
  const found = (p: number, f: Found) => void (byPara.get(p)?.push(f) ?? byPara.set(p, [f]))
  for (const click of elements(steps)) {
    for (const group of elements(childList(click))) {
      for (const effect of elements(childList(group))) {
        const at = rangesOf(effect, sid)?.flatMap((r) => [Number(getAttr(r, 'st')), Number(getAttr(r, 'end'))])
        if (at && at.every((p) => p === at[0])) found(at[0], { click, group, effect })
      }
    }
  }
  for (let i = 0; i < count; i++) {
    if (had.has(i)) continue
    const before = i > 0 ? (byPara.get(i - 1) ?? []) : []
    const near = before.length ? before : (byPara.get(i + 1) ?? [])
    const after = before.length > 0
    // (a paragraph before the first: in front of it, the first effect first)
    for (const f of after ? near : [...near].reverse()) {
      const point = (x: RNode) =>
        each(x, (n) => {
          if (local(n.q) === 'pRg') (setAttr(n, 'st', String(i)), setAttr(n, 'end', String(i)))
        })
      const list = childList(f.group)!
      if (nodeType(f.effect) === 'clickEffect') {
        // a click of its own, with this effect alone
        const effect = fresh(f.effect)
        point(effect)
        const made = stepOf(f.click, f.group, effect, fresh)
        // (the step of the slide's start is the first one's alone)
        if (after) onClick(made.click)
        steps.c.splice(steps.c.indexOf(f.click) + (after ? 1 : 0), 0, made.click)
        found(i, { ...made, effect })
      } else {
        const made = fresh(f.effect)
        point(made)
        list.c.splice(list.c.indexOf(f.effect) + (after ? 1 : 0), 0, made)
        found(i, { click: f.click, group: f.group, effect: made })
      }
    }
  }
}
