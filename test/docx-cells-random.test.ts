/**
 * Selections with an end in a table cell, in made-up documents of paragraphs, sections and tables (cells of several
 * paragraphs, merged ones, tables in cells, hidden text): Delete, typing, Undo and Redo show what the saved file has, and
 * what was suggested is taken back whole by Reject all (#215).
 * More of them: FROM=1000 SEEDS=2000 bun test test/docx-cells-random.test.ts
 */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opDelete, opInsert } from '../src/react/edit/input'
import { bareDocx, para } from './docx-builder'
import { load, textOf } from './docx-table-harness'

/** numbers in [0, n), the same ones for a seed */
const numbers = (seed: number) => (n: number) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}

const HIDE = '<w:rPr><w:vanish/></w:rPr>'
function body(rnd: (n: number) => number) {
  let letter = 0
  const word = () => String.fromCharCode(97 + (letter++ % 24)).repeat(1 + rnd(3)).replace('x', 'y')
  const text = (sect = false) => `<w:p>${sect ? '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>' : ''}${rnd(5) ? `<w:r><w:t>${word()}</w:t></w:r>` : ''}</w:p>`
  const hidden = () => `<w:p><w:pPr>${HIDE}</w:pPr>${rnd(3) ? `<w:r>${HIDE}<w:t>${word()}</w:t></w:r>` : ''}</w:p>`
  const cell = (deep: boolean, pr = '') => {
    let inner = ''
    for (let i = rnd(3); i; i--) inner += rnd(6) ? text() : rnd(2) ? hidden() : deep ? '' : grid(true)
    return `<w:tc><w:tcPr>${pr}</w:tcPr>${inner}${rnd(12) ? text() : hidden()}</w:tc>`
  }
  const grid = (deep = false): string => {
    const cols = 1 + rnd(3)
    let rows = ''
    for (let i = 1 + rnd(3); i; i--) rows += `<w:tr>${cols > 1 && !rnd(4) ? cell(deep, `<w:gridSpan w:val="${cols}"/>`) : Array.from({ length: cols }, () => cell(deep)).join('')}</w:tr>`
    return `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(cols)}</w:tblGrid>${rows}</w:tbl>`
  }
  let out = grid()
  for (let i = 1 + rnd(5); i; i--) {
    const kind = rnd(12)
    out += kind < 5 ? text() : kind < 6 ? text(true) : grid()
  }
  return (rnd(2) ? text() : '') + out + para('End')
}

const shown = (blocks: Block[]): string =>
  blocks.map((b) => (b.t === 'p' ? textOf(b) + (b.runs.some((r) => r.t === 'shape') ? '~' : '') : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => shown(c.blocks)).join('|')).join(' // ')}]` : '§')).join('/')

async function check(seed: number): Promise<boolean> {
  const rnd = numbers(seed)
  const d = await load(await bareDocx(body(rnd)))
  // the paragraphs that take text; an end of the selection is where one can be put: in text that is seen
  const seen = (p: Paragraph) => (p.runs.length ? !!textOf(p) : !(p.caret as { s?: { vanish?: boolean } } | undefined)?.s?.vanish)
  const places = d.blocks.flatMap((b, i) => (b.t === 'p' ? [String(i)] : b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => c.blocks.map((_, pi) => `${i}.${ri}.${ci}.${pi}`))) : [])).filter((pa) => { const p = d.ed.para(pa); return p && seen(p) })
  const pick = () => { const k = rnd(places.length); return { k, pa: places[k], o: rnd(textOf(d.ed.para(places[k])!).length + 1) } }
  const [x, y] = [pick(), pick()]
  if (!x.pa.includes('.') && !y.pa.includes('.')) return d.close(), false
  // (one from a paragraph to another in one cell is as one outside tables: it takes nothing over a table there, and
  // suggested it takes hidden text for good)
  const list = (pa: string) => pa.slice(0, pa.lastIndexOf('.'))
  if (list(x.pa) === list(y.pa) && x.pa !== y.pa) return d.close(), false
  const sel = { a: { pa: x.pa, o: x.o }, f: { pa: y.pa, o: y.o } }
  const start = shown(d.blocks)
  const at = `seed ${seed}: ${start} from ${x.pa}:${x.o} to ${y.pa}:${y.o}`
  const steps: string[] = []
  const same = async (step: string, want?: string) => {
    await d.settle()
    const now = shown(d.blocks)
    steps.push(`${step}: ${now}`)
    const again = await d.reopen()
    const saved = shown(again.blocks)
    again.close()
    if (saved !== now || (want !== undefined && now !== want)) throw new Error(`${at}\n${steps.join('\n')}\nin the file: ${saved}${want === undefined ? '' : `\nwanted: ${want}`}`)
    return now
  }
  const back = async (tries = 3) => {
    while (d.ed.canUndo && tries--) d.ed.undo()
    await same('Undo', start)
  }
  for (const typed of ['', 'X']) {
    const act = () => (typed ? opInsert(d.ed, sel, typed) : opDelete(d.ed, sel))
    // suggested: nothing leaves the file, and rejecting all of it, read again, gives the document as it was
    d.ed.tracking = true
    act()
    const marked = await same(`Suggested ${typed}`)
    if (marked.replace('X', '') !== start || marked.length !== start.length + typed.length) throw new Error(`${at}\nsuggested: ${marked}`)
    const read = await d.reopen()
    read.ed.review(false, true)
    await read.settle()
    const left = `${shown(read.blocks)} ${(await read.xml()).match(/<w:(del|ins) [^>]*>/)?.[0] ?? ''}`.trim()
    read.close()
    if (left !== start) throw new Error(`${at}\n${steps.join('\n')}\nrejected: ${left}`)
    await back()
    d.ed.tracking = false
    act()
    const after = await same(typed ? 'Typed' : 'Delete')
    // (seen: hidden text is not read as text)
    if (typed && !after.includes('X')) throw new Error(`${at}\ntyped, and not seen: ${after}`)
    if (d.ed.canUndo) {
      const steps = typed && x.pa !== y.pa ? 2 : 1
      await back(steps)
      for (let i = 0; i < steps; i++) d.ed.canRedo && d.ed.redo()
      await same('Redo', after)
      await back()
    } else if (after !== start) throw new Error(`${at}\nchanged with no step to undo: ${after}`)
  }
  d.close()
  return true
}

test('what is shown after Delete, typing, Undo and Redo is what the file has, and Reject all gives the document back', async () => {
  const failed: string[] = []
  let done = 0
  const [from, n] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 80)]
  for (let seed = from; seed < from + n; seed++) await check(seed).then((x) => (done += +x), (e) => failed.push(e instanceof Error ? e.message : String(e)))
  if (failed.length) console.log(`${failed.length} of ${n}\n${failed.slice(0, 8).join('\n\n')}`)
  expect(failed.length).toBe(0)
  expect(done).toBeGreaterThan(n / 2)
}, 600_000)
