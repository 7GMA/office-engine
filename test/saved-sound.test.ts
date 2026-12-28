/**
 * Random edits of the sample files, and what is saved of them checked as a package (test/package-closed.ts): every id
 * has its relationship and every relationship its part, every part has a content type and is well-formed XML, and after
 * edits that delete nothing no formula leads nowhere that did not before. `SOUND_SEEDS`: how many runs per file.
 *
 * What it guards: no edit of any kind, in any order, leaves a file a reader calls damaged. At the default number of
 * runs `sample.ods` is the case that found one (a note written back with an empty date, #349) and the others are sound
 * before and after; with many runs it also reached a comment lost on a sheet added after one was deleted.
 */
import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { SheetOp } from '../src/core/xlsx/types'
import { docxDriver } from './collab-fuzz-docx'
import { registerDriver, runSeed } from './collab-fuzz-lib'
import { lostReferences, packageProblems, unzipBlob } from './package-closed'

const SEEDS = Number(process.env.SOUND_SEEDS ?? 2)
const sample = async (name: string) => new Blob([await Bun.file(`${import.meta.dir}/../playground/public/samples/${name}`).arrayBuffer()])

const random = (seed: number) => {
  let s = seed * 2654435761 + 1
  const next = () => ((s = (s * 1664525 + 1013904223) % 4294967296) / 4294967296)
  const int = (n: number) => Math.floor(next() * n)
  return { int, pick: <T>(list: readonly T[]) => list[int(list.length)] }
}
type Rand = ReturnType<typeof random>

/** names and texts a writer of XML or of formulas can get wrong */
const ODD = ["My Sheet", "A & <B>", "It's", "US$'000 $& $$", '"quoted"', 'Ünïcode 表', 'R1C1', 'A1']

async function open(src: Blob, name: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = (await engine.open(src, { name })) as any
  return { engine, info, events }
}

async function xlsxEdit(o: Awaited<ReturnType<typeof open>>, sheets: any[], r: Rand, deleting: boolean, log: string[]) {
  const i = r.int(sheets.length)
  const at = () => ({ r: r.int(12), c: r.int(6) })
  const range = () => {
    const a = at()
    return { r0: a.r, c0: a.c, r1: a.r + r.int(3), c1: a.c + r.int(3) }
  }
  const quoted = (s: string) => `'${s.replace(/'/g, "''")}'`
  const run = async (method: string, args: unknown[]) => {
    log.push(`${method} ${JSON.stringify(args)}`)
    const res: any = await o.engine.call(method as never, args as never)
    if (res?.sheets) sheets.splice(0, sheets.length, ...res.sheets)
  }
  const loaded = async (sheet: number) => {
    await o.engine.call('xlsx.load', [sheet])
    for (let k = 0; k < 1000 && !o.events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === sheet && e.data.done); k++) await new Promise((res) => setTimeout(res, 2))
  }
  await loaded(i)
  const sheetOp = (op: SheetOp) => run('xlsx.sheetOp', [i, op])
  const kinds = ['text', 'formula', 'format', 'insert', 'insert', 'merge', 'size', 'sort', 'rename', 'duplicate', 'add', 'move', 'comment', ...(deleting ? ['deleteCells', 'deleteCells', 'deleteCells', 'deleteSheet', 'deleteSheet'] : [])]
  switch (r.pick(kinds)) {
    case 'text':
      return run('xlsx.set', [i, [{ ...at(), input: r.pick([...ODD, '12.5', '2026-01-02', '']) }]])
    case 'formula': {
      const other = quoted(r.pick(sheets).name)
      const run3d = `'${r.pick(sheets).name.replace(/'/g, "''")}:${r.pick(sheets).name.replace(/'/g, "''")}'`
      return run('xlsx.set', [i, [{ r: 20 + r.int(5), c: r.int(6), input: r.pick(['=A1+B2', `=${other}!A1`, `=SUM(${run3d}!A1:B2)`, `=SUM(${other}!A:A)`, `="x$'"&A2`]) }]])
    }
    case 'format':
      return run('xlsx.format', [i, range(), r.pick([{ b: true }, { numFmt: '0.00' }, { fill: '#ffcc00' }])])
    case 'insert':
      return sheetOp({ op: r.pick(['insertRows', 'insertCols'] as const), at: r.int(8), n: 1 + r.int(3) })
    case 'merge':
      return sheetOp({ op: 'merge', range: range() })
    case 'size':
      return sheetOp(r.pick<SheetOp>([{ op: 'colWidth', c0: 1, c1: 2, px: 40 + r.int(200) }, { op: 'rowHeight', r0: 1, r1: 2, px: 30 }, { op: 'freeze', rows: r.int(3), cols: r.int(2) }, { op: 'hideRows', a: 3, b: 4, hidden: true }, { op: 'gridlines', show: false }]))
    case 'sort': {
      const g = range()
      return run('xlsx.sheetOp', [i, { op: 'sort', range: { ...g, r1: g.r0 + 4 }, col: g.c0, desc: !!r.int(2) }])
    }
    case 'rename':
      return run('xlsx.bookOp', [{ op: 'rename', index: i, name: `${r.pick(ODD)} ${r.int(100)}` }])
    case 'duplicate':
      return sheets.length < 8 ? run('xlsx.bookOp', [{ op: 'duplicate', index: i }]) : undefined
    case 'add':
      return sheets.length < 8 ? run('xlsx.bookOp', [{ op: 'add', after: i }]) : undefined
    case 'move':
      return run('xlsx.bookOp', [{ op: 'move', from: i, to: r.int(sheets.length) }])
    case 'comment': {
      const list: any[] = (await o.engine.call('comments.list', [])) as any
      const id = `{${String(r.int(1e8)).padStart(8, '0')}-1111-4111-8111-111111111111}`
      const root = list.length ? r.pick(list.filter((c) => !c.parent)) : undefined
      if (root && r.int(2)) return run('comments.set', r.int(2) ? [root.id, { ...root, done: true }] : [id, { id, parent: root.id, author: { name: r.pick(ODD) }, time: '2026-11-07T09:00:00Z', text: r.pick(ODD) }])
      return run('comments.set', [id, { id, author: { name: r.pick(ODD) }, time: '2026-11-07T09:00:00Z', text: r.pick(ODD), at: { sheet: sheets[i].path, ...at() } }])
    }
    case 'deleteCells':
      return sheetOp({ op: r.pick(['deleteRows', 'deleteCols'] as const), at: r.int(8), n: 1 + r.int(3) })
    case 'deleteSheet':
      return sheets.length > 1 ? run('xlsx.bookOp', [{ op: 'delete', index: i }]) : undefined
  }
}

async function pptxEdit(o: Awaited<ReturnType<typeof open>>, slides: any[], r: Rand, deleting: boolean, log: string[]) {
  const i = r.int(slides.length)
  const run = async (method: string, args: unknown[]) => {
    log.push(`${method} ${JSON.stringify(args)}`)
    const res: any = await o.engine.call(method as never, args as never)
    if (method === 'pptx.slides') slides.splice(0, slides.length, ...res.slides)
  }
  const model: any = await o.engine.call('pptx.slide', [i])
  const els: any[] = model.els.filter((e: any) => e.top !== undefined)
  const el = els.length ? r.pick(els) : undefined
  const box = { x: r.int(600), y: r.int(400), w: 50 + r.int(200), h: 40 + r.int(100), rot: 0 }
  switch (r.pick(['add', 'duplicate', 'move', 'hide', 'text', 'shape', 'shape', 'comment', 'comment', ...(deleting ? ['delete', 'deleteShape'] : [])])) {
    case 'add':
      return run('pptx.slides', [{ op: 'add', after: i, layout: r.pick(['title', 'content', 'blank']) }])
    case 'duplicate':
      return slides.length < 12 ? run('pptx.slides', [{ op: 'duplicate', index: i }]) : undefined
    case 'move':
      return run('pptx.slides', [{ op: 'move', from: i, to: r.int(slides.length) }])
    case 'hide':
      return run('pptx.slides', [{ op: 'hide', index: i, hidden: !r.int(2) }])
    case 'text':
      return el?.text && el.sid !== undefined ? run('pptx.setText', [i, el.sid, [{ runs: [{ text: r.pick(ODD) }] }]]) : undefined
    case 'shape':
      return run('pptx.shapes', [i, [!el || r.int(3) === 0 ? { op: 'insert', kind: r.pick(['rect', 'textbox']), box, text: r.pick(ODD) } : r.pick<object>([{ op: 'duplicate', top: el.top, dx: 9 }, { op: 'xfrm', top: el.top, box }, { op: 'fill', top: el.top, color: '#ff0000' }, { op: 'order', top: el.top, to: 'front' }])]])
    case 'comment': {
      const list: any[] = (await o.engine.call('comments.list', [])) as any
      const id = `{${String(r.int(1e8)).padStart(8, '0')}-2222-4222-8222-222222222222}`
      const root = list.length ? r.pick(list.filter((c) => !c.parent)) : undefined
      if (root && r.int(2)) return run('comments.set', r.int(2) ? [root.id, { ...root, done: true }] : [id, { id, parent: root.id, author: { name: r.pick(ODD) }, time: '2026-11-07T09:00:00Z', text: r.pick(ODD) }])
      return run('comments.set', [id, { id, author: { name: r.pick(ODD) }, time: '2026-11-07T09:00:00Z', text: r.pick(ODD), at: { slide: slides[i].path, x: r.int(500), y: r.int(300) } }])
    }
    case 'delete':
      return slides.length > 1 ? run('pptx.slides', [{ op: 'delete', index: i }]) : undefined
    case 'deleteShape':
      return el ? run('pptx.shapes', [i, [{ op: 'delete', top: el.top }]]) : undefined
  }
}

/** the problems of what is saved of `name` after random edits, each with the edits that led to it */
async function unsound(name: string, seed: number, deleting: boolean, edits = 25): Promise<string[]> {
  const src = await sample(name)
  const o = await open(src, name)
  const kind: string = o.info.kind
  // what is compared with: the file as saved without an edit (the file opened may not be an OOXML package)
  if (kind === 'docx') await o.engine.call('docx.start', [])
  const before = await unzipBlob((await o.engine.call('save', [])) as Blob)
  const r = random(seed)
  const log: string[] = []
  const list = [...(kind === 'xlsx' ? o.info.xlsx.sheets : kind === 'pptx' ? o.info.pptx.slides : [])]
  for (let i = 0; i < edits; i++) {
    try {
      if (kind === 'xlsx') await xlsxEdit(o, list, r, deleting, log)
      else if (kind === 'pptx') await pptxEdit(o, list, r, deleting, log)
    } catch (e) {
      // (an edit may be refused, with a message: a merged range sorted, a name taken)
      log.push(`  refused: ${(e as Error).message}`)
    }
  }
  const after = await unzipBlob((await o.engine.call('save', [])) as Blob)
  const problems = packageProblems(after, before)
  // (what the file as saved untouched has wrong is told apart)
  const had = new Set(packageProblems(before))
  if (!deleting && lostReferences(after) > lostReferences(before)) problems.push(`${lostReferences(after) - lostReferences(before)} #REF! more than before`)
  return [...had].map((p) => `untouched: ${p}`).concat(problems.filter((p) => !had.has(p)).map((p) => `${p}\n    ${log.join('\n    ')}`))
}

/**
 * A document is edited as the collaboration fuzzer edits one (test/collab-fuzz-docx.ts), by one person, and the file
 * it saves at the end is the one checked. The edits delete text and table rows too.
 */
async function unsoundDocx(name: string, seed: number): Promise<string[]> {
  const saved = new Map<string, string>()
  const src = await sample(name)
  registerDriver('docx', {
    ...docxDriver,
    base: async () => src,
    normalize: (part, text) => {
      saved.set(part, text)
      return docxDriver.normalize(part, text)
    },
  })
  try {
    // (what the fuzzer itself checks, that copies agree, is its own tests' business: only the saved file is read here)
    const failure = await runSeed('docx', seed, { clients: 1, ops: 40 })
    if (!saved.has('[Content_Types].xml')) return [`nothing was saved: ${failure?.kind}: ${failure?.message}`]
    const z = Object.fromEntries([...saved].map(([p, t]) => [p, t.startsWith('bin:') ? new Uint8Array(Buffer.from(t.slice(4), 'base64')) : new TextEncoder().encode(t)]))
    const o = await open(src, name)
    await o.engine.call('docx.start', [])
    const before = await unzipBlob((await o.engine.call('save', [])) as Blob)
    const had = new Set(packageProblems(before))
    return [...[...had].map((p) => `untouched: ${p}`), ...packageProblems(z, before).filter((p) => !had.has(p)).map((p) => `${p}\n    ${failure?.trace.join('\n    ') ?? ''}`)]
  } finally {
    registerDriver('docx', docxDriver)
  }
}

const SHEETS_AND_SLIDES = ['sample.xlsx', 'sample.xls', 'sample.ods', 'sample.csv', 'sample.numbers', 'sample.pptx', 'sample.ppt', 'sample.odp', 'sample.key']
const DOCUMENTS = ['sample.docx', 'sample.doc', 'sample.odt', 'sample.rtf', 'sample.pages', 'tracked.docx']

describe('what is saved of a sample after random edits is a sound package', () => {
  for (const name of SHEETS_AND_SLIDES)
    test(name, async () => {
      for (let seed = 1; seed <= SEEDS; seed++) for (const deleting of [false, true]) expect([seed, deleting, await unsound(name, seed, deleting)]).toEqual([seed, deleting, []])
    }, 30000 * SEEDS)
  for (const name of DOCUMENTS)
    test(name, async () => {
      for (let seed = 1; seed <= SEEDS; seed++) expect([seed, await unsoundDocx(name, seed)]).toEqual([seed, []])
    }, 30000 * SEEDS)
})
