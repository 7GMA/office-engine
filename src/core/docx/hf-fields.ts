/**
 * The fields and the lines of text of a header or footer part, which its dialog shows, the fields as tokens in the text,
 * and writes back from them. One list for both: what reads the part to show it and what writes it anew each get theirs from here, over their own tree
 * of its XML, so that a token means the same field to both.
 */
import { fieldLabel, fieldTokens } from './spec'
import type { StyleSheet } from './styles'
import { overStyles } from './toggle'

/** what the list needs of an XML tree (a child that is no element has the name '') */
export interface FieldTree<N> {
  name(n: N): string
  attr(n: N, name: string): string | undefined
  kids(n: N): readonly N[]
  text(n: N): string
}

export interface PartField<N> {
  /** what the dialog shows for it, `{DATE}`; '' for a field that is deleted: not shown, and gone with a rewrite */
  token: string
  /** its `begin` mark, or the `w:fldSimple` */
  at: N
  /** the runs (or simple fields) it is in, each with the first and the last of its children that are the field's */
  pieces: { run: N; from: number; to: number }[]
}

const RUNS: ReadonlySet<string> = new Set(['r', 'oMath', 'oMathPara', 'fldSimple'])
/** what has no paragraph or run the dialog shows */
const APART: ReadonlySet<string> = new Set(['pPr', 'rPr', 'tbl', 'Fallback'])

/** a field that ends in another paragraph than it begins in */
export interface FarField<N> {
  /** the lines of the dialog it begins and ends in; a half: behind that line, in a table */
  from: number
  to: number
  /** its marks and all that stands in its instruction: none of it is shown, on the page or in the dialog */
  own: N[]
}

/**
 * The fields over several paragraphs of `root`, but for those in the instruction of another; and `near`, the marks of
 * all others. (A mark with no other to it is of no field.)
 */
export function farFields<N>(root: readonly N[], tree: FieldTree<N>): { far: FarField<N>[]; near: Set<N> } {
  const all: { n: N; type: string | undefined; line: number; p: number }[] = []
  let line = -0.5
  let lines = 0
  let paras = 0
  const walk = (list: readonly N[], table: boolean) => {
    for (const n of list) {
      const name = tree.name(n)
      if (!name || (APART.has(name) && name !== 'tbl')) continue
      if (name === 'p') paras++, (line = table ? Math.floor(line) + 0.5 : lines++)
      if (name === 'fldSimple') all.push({ n, type: undefined, line, p: paras })
      if (name !== 'r') walk(tree.kids(n), table || name === 'tbl')
      else for (const c of tree.kids(n)) if (!['', 'rPr'].includes(tree.name(c))) all.push({ n: c, type: tree.name(c) === 'fldChar' ? tree.attr(c, 'fldCharType') : undefined, line, p: paras })
    }
  }
  walk(root, false)
  const near = new Set<N>()
  /** those over several paragraphs, by both their marks */
  const ends = new Set<N>()
  const begun: { n: N; p: number }[] = []
  for (const { n, type, p } of all) {
    if (type === 'begin') begun.push({ n, p })
    else if (type === 'end' && begun.length) {
      const b = begun.pop()!
      for (const m of [b.n, n]) (b.p === p ? near : ends).add(m)
    }
  }
  const far: FarField<N>[] = []
  /** the fields open: one over several paragraphs, or undefined; `asking`: the one whose instruction is read, and how many are open in it */
  const open: (FarField<N> | undefined)[] = []
  let asking: FarField<N> | undefined
  let within = 0
  for (const { n, type, line } of all) {
    const begins = type === 'begin' && (near.has(n) || ends.has(n))
    const closes = type === 'end' && (near.has(n) || ends.has(n))
    if (asking) {
      asking.own.push(n)
      if (begins) within++
      else if (within) within -= closes ? 1 : 0
      else if (type === 'separate') asking = undefined
      else if (closes) (asking.to = line), (asking = undefined), open.pop()
    } else if (begins) {
      const f = ends.has(n) ? { from: line, to: line, own: [n] } : undefined
      if (f) far.push((asking = f))
      open.push(f)
    } else if (open.length && (closes || type === 'separate')) {
      const f = open[open.length - 1]
      f?.own.push(n)
      if (closes) {
        if (f) f.to = line
        open.pop()
      }
    }
  }
  return { far, near }
}

/**
 * The fields that begin and end in one paragraph of `root`'s own (not of a table or a text box), outer ones only, also
 * those in the result of one over several paragraphs. (What is in the instruction of such a one is part of that.)
 */
export function partFieldList<N>(root: readonly N[], tree: FieldTree<N>): PartField<N>[] {
  const { far, near } = farFields(root, tree)
  const unseen = new Set(far.flatMap((f) => f.own))
  const found: { label: string; gone: boolean; at: N; pieces: PartField<N>['pieces'] }[] = []
  const paragraph = (p: N) => {
    let depth = 0
    let open: (typeof found)[number] | undefined
    let instr = ''
    let result = false
    const one = (run: N, gone: boolean) => {
      if (tree.name(run) !== 'r') {
        if (depth) open!.pieces.push({ run, from: 0, to: tree.kids(run).length - 1 })
        else if (tree.name(run) === 'fldSimple' && !unseen.has(run)) {
          found.push({ label: fieldLabel(tree.attr(run, 'instr') ?? ''), gone, at: run, pieces: [{ run, from: 0, to: tree.kids(run).length - 1 }] })
        }
        return
      }
      const kids = tree.kids(run)
      let from = depth ? 0 : -1
      let to = kids.length - 1
      /** the field that ends in this run, where another begins after it */
      kids.forEach((c, i) => {
        const tag = tree.name(c)
        if (depth === 1 && !result && (tag === 'instrText' || tag === 'delInstrText')) instr += tree.text(c)
        if (depth && (tag === 'delInstrText' || tag === 'delText')) open!.gone = true
        if (tag !== 'fldChar') return
        const type = near.has(c) && !unseen.has(c) ? tree.attr(c, 'fldCharType') : tree.attr(c, 'fldCharType') === 'separate' ? 'separate' : undefined
        if (type === 'begin' && !depth++) {
          from = i
          to = kids.length - 1
          instr = ''
          result = false
          open = { label: '', gone, at: c, pieces: [] }
        } else if (type === 'separate' && depth === 1) result = true
        else if (type === 'end' && depth && !--depth) {
          to = i
          open!.pieces.push({ run, from, to })
          found.push({ ...open!, label: fieldLabel(instr) })
          from = -1
        }
      })
      if (depth && from >= 0) open!.pieces.push({ run, from, to: kids.length - 1 })
    }
    const under = (n: N, gone: boolean) => {
      for (const c of tree.kids(n)) {
        const name = tree.name(c)
        if (!name || APART.has(name)) continue
        if (RUNS.has(name)) one(c, gone)
        else under(c, gone || name === 'del' || name === 'moveFrom')
      }
    }
    under(p, false)
  }
  const walk = (list: readonly N[]) => {
    for (const n of list) {
      const name = tree.name(n)
      if (name === 'p') paragraph(n)
      else if (name && !APART.has(name)) walk(tree.kids(n))
    }
  }
  walk(root)
  const tokens = fieldTokens(found.filter((f) => !f.gone).map((f) => f.label))
  let k = 0
  return found.map((f) => ({ token: f.gone ? '' : tokens[k++], at: f.at, pieces: f.pieces }))
}

/** what a stretch of a line's text is in the part */
export interface LineSpot<N> {
  at: number
  len: number
  /** the child of a run that is the text (`w:t`, `w:tab`…); of a field all it is made of (a `w:fldSimple` is its own run) */
  nodes: { run: N; node: N }[]
  field: boolean
}

/** a paragraph of the part's own (not of a table or a text box): a line of the dialog */
export interface PartLine<N> {
  p: N
  text: string
  /** where the text is, in its order */
  spots: LineSpot<N>[]
  /** it holds what the dialog does not show and only it has: a picture, a shape, an equation, a symbol */
  holds: boolean
}

const OBJECTS: ReadonlySet<string> = new Set(['drawing', 'pict', 'object', 'contentPart', 'sym', 'oMath', 'oMathPara'])

/** the lines of the part `root` as its dialog shows them: no text that is hidden or that a tracked change deletes */
export function partLines<N>(root: readonly N[], tree: FieldTree<N>, styles: StyleSheet): PartLine<N>[] {
  const kid = (n: N | undefined, name: string) => (n === undefined ? undefined : tree.kids(n).find((c) => tree.name(c) === name))
  const val = (n: N | undefined) => (n === undefined ? undefined : tree.attr(n, 'val'))
  const paras: N[] = []
  const walk = (list: readonly N[]) => {
    for (const n of list) {
      const name = tree.name(n)
      if (name === 'p') paras.push(n)
      else if (name && !APART.has(name)) walk(tree.kids(n))
    }
  }
  walk(root)
  const fields = new Map<N, PartField<N>>()
  const covered = new Set<N>()
  for (const f of partFieldList(root, tree)) {
    fields.set(f.at, f)
    for (const { run, from, to } of f.pieces) (tree.name(run) === 'r' ? tree.kids(run).slice(from, to + 1) : [run]).forEach((n) => covered.add(n))
  }
  const eachRun = (n: N, fn: (run: N, gone: boolean) => void, gone = false) => {
    for (const c of tree.kids(n)) {
      const name = tree.name(c)
      if (!name || APART.has(name)) continue
      if (name === 'r') fn(c, gone)
      // (an equation is an object: its letters are not a line's, but places in fractions, roots…)
      else if (fields.has(c) || covered.has(c) || OBJECTS.has(name)) fn(c, gone)
      else eachRun(c, fn, gone || name === 'del' || name === 'moveFrom')
    }
  }
  const unseen = new Set(farFields(root, tree).far.flatMap((f) => f.own))
  const objects = (n: N): boolean => tree.kids(n).some((c) => OBJECTS.has(tree.name(c)) || objects(c))
  return paras.map((p) => {
    const spots: LineSpot<N>[] = []
    let text = ''
    let holds = false
    const style = styles.para(val(kid(kid(p, 'pPr'), 'pStyle')))
    const base = overStyles({ ...styles.docRs }, style.rs, styles.docRs)
    const hidden = (run: N) => {
      const rPr = kid(run, 'rPr')
      const own = kid(rPr, 'vanish')
      return own ? !/^(0|false|off)$/.test(val(own) ?? '') : !!overStyles(base, styles.char(val(kid(rPr, 'rStyle'))), styles.docRs).vanish
    }
    const put = (t: string, nodes: LineSpot<N>['nodes'], field = false) => {
      if (!t) return
      spots.push({ at: text.length, len: t.length, nodes, field })
      text += t
    }
    const putField = (f: PartField<N> | undefined) => {
      const all = f?.pieces.flatMap(({ run, from, to }) => (tree.name(run) !== 'r' ? [{ run, node: run }] : tree.kids(run).slice(from, to + 1).flatMap((node) => (['', 'rPr'].includes(tree.name(node)) ? [] : [{ run, node }]))))
      if (f && all) put(f.token, all, true)
    }
    eachRun(p, (run, gone) => {
      if (tree.name(run) !== 'r') {
        holds ||= OBJECTS.has(tree.name(run)) && !covered.has(run)
        return putField(fields.get(run))
      }
      holds ||= objects(run)
      const none = gone || hidden(run)
      for (const c of tree.kids(run)) {
        putField(fields.get(c))
        if (none || covered.has(c) || unseen.has(c)) continue
        switch (tree.name(c)) {
          case 't': put(tree.text(c).replace(/\r\n|[\t\r\n]/g, ' '), [{ run, node: c }]); break
          case 'tab': put('\t', [{ run, node: c }]); break
          // (a break in the paragraph is a space: a line of the dialog is a paragraph)
          case 'br': if (tree.attr(c, 'type') !== 'page') put(' ', [{ run, node: c }]); break
          case 'cr': put(' ', [{ run, node: c }]); break
          case 'noBreakHyphen': put('\u2011', [{ run, node: c }]); break
          case 'softHyphen': put('\u00AD', [{ run, node: c }]); break
        }
      }
    })
    return { p, text, spots, holds }
  })
}
