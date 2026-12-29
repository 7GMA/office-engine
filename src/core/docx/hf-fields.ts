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

/** the fields that begin and end in one paragraph of `root`'s own (not of a table or a text box), outer ones only */
export function partFieldList<N>(root: readonly N[], tree: FieldTree<N>): PartField<N>[] {
  const found: { label: string; gone: boolean; at: N; pieces: PartField<N>['pieces'] }[] = []
  const paragraph = (p: N) => {
    let depth = 0
    let open: (typeof found)[number] | undefined
    let instr = ''
    let result = false
    const one = (run: N, gone: boolean) => {
      if (tree.name(run) !== 'r') {
        if (depth) open!.pieces.push({ run, from: 0, to: tree.kids(run).length - 1 })
        else if (tree.name(run) === 'fldSimple') {
          const label = fieldLabel(tree.attr(run, 'instr') ?? '')
          if (label) found.push({ label, gone, at: run, pieces: [{ run, from: 0, to: tree.kids(run).length - 1 }] })
        }
        return
      }
      const kids = tree.kids(run)
      let from = depth ? 0 : -1
      let to = kids.length - 1
      const done = () => {
        const label = fieldLabel(instr)
        if (label) found.push({ ...open!, label })
      }
      /** the field that ends in this run, where another begins after it */
      kids.forEach((c, i) => {
        const tag = tree.name(c)
        if (depth === 1 && !result && (tag === 'instrText' || tag === 'delInstrText')) instr += tree.text(c)
        if (depth && (tag === 'delInstrText' || tag === 'delText')) open!.gone = true
        if (tag !== 'fldChar') return
        const type = tree.attr(c, 'fldCharType')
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
          done()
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
  /** it holds what the dialog does not show and only it has: a picture, a shape, an equation, a symbol, an end of a field that goes on in another paragraph */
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
  // the marks of the fields that are not in the list (a link, one over several paragraphs): one never ended hides nothing
  const ended = new Set<N>()
  /** how many of them go on in a paragraph: for each, what it has more than the one before it */
  const across = new Int32Array(paras.length + 1)
  const begun: { mark: N; i: number }[] = []
  const mark = (c: N) => (tree.name(c) === 'fldChar' ? tree.attr(c, 'fldCharType') : undefined)
  paras.forEach((p, i) =>
    eachRun(p, (run) => {
      for (const c of tree.kids(run)) {
        const type = mark(c)
        if (type === 'begin') begun.push({ mark: c, i })
        else if (type === 'end') {
          const b = begun.pop()
          if (b) ended.add(b.mark).add(c)
          if (b?.i !== i) across[b?.i ?? i]++, across[i + 1]--
        }
      }
    }),
  )
  for (const { i } of begun) across[i]++, across[i + 1]--
  for (let i = 1; i < paras.length; i++) across[i] += across[i - 1]
  const objects = (n: N): boolean => tree.kids(n).some((c) => OBJECTS.has(tree.name(c)) || objects(c))
  /** the open fields, each whether it is in its result, and how many are not */
  const open: boolean[] = []
  let asking = 0
  return paras.map((p, i) => {
    const spots: LineSpot<N>[] = []
    let text = ''
    let holds = across[i] > 0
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
        const type = mark(c)
        if (covered.has(c)) continue
        if (type === 'begin' && ended.has(c)) open.push(false), asking++
        else if (type === 'separate' && open.length) {
          if (!open[open.length - 1]) asking--
          open[open.length - 1] = true
        } else if (type === 'end' && ended.has(c) && !open.pop()) asking--
        if (none || asking) continue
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
