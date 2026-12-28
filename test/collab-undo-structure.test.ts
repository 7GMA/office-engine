/**
 * Shared undo stays through changes of rows, columns, sheets and slides (#432): what was done before one is taken back
 * where the change put it. The measure: undoing all of one's own edits after others changed the structure gives the
 * document their changes alone would have given.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { getLocalHistory } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { transformX, type XOp } from '../src/collab/xlsx-ops'
import { readableRecord } from '../src/collab/xlsx-record'
import type { PresentationMeta, SlideOp } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { BookOp, SheetOp } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { baseOf, prepareOf, Wire } from './collab-fuzz-lib'
import { book, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Format = 'xlsx' | 'pptx'
type Copy = { client: DocumentClient; collab: Collab }

// (with a styles part: without one the first format makes it, and a rolled-back one leaves it, as no real workbook does)
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>'

const workbook = () =>
  book({
    styles: STYLES,
    sheets: [
      {
        name: 'Data',
        rows: rows([
          ['name', 'qty', 'double', 'sum'],
          ['apple', 3, { f: 'B2*2', v: 6 }, { f: 'SUM(B2:B5)', v: 14 }],
          ['pear', 2, { f: 'B3*2', v: 4 }],
          ['plum', 4, { f: 'B4*2', v: 8 }],
          ['fig', 5, { f: 'B5*2', v: 10 }],
        ]),
      },
      { name: 'Other', rows: rows([[1, { f: 'Data!B3+1', v: 3 }]]) },
      { name: 'Last', rows: rows([['z']]) },
    ],
  })

async function join(format: Format, hub: CollabHub, name: string, src: Blob, base = 0, latency: () => number = () => 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  await prepareOf(format, client)
  if (format === 'xlsx') for (const s of client.info.xlsx!.sheets) await client.call('xlsx.load', s.index)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'r', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(2)
  expect(collab.status).toBe('live')
  return { client, collab }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

async function room(format: Format = 'xlsx', latency?: () => number) {
  const hub = new CollabHub()
  const file = format === 'xlsx' ? await workbook() : await baseOf('pptx')
  const a = await join(format, hub, 'Ann', file, 0, latency)
  const b = await join(format, hub, 'Bob', file, 0, latency)
  return { hub, file, a, b, all: [a, b] }
}

const digest = (c: Copy) => c.client.direct('collab.digest')

async function parts(c: Copy): Promise<Record<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
  const out: Record<string, string> = {}
  // (that a formula was written and rolled back again leaves the file asking for a recalculation: not the document)
  for (const e of zip.list()) if (!e.name.endsWith('/')) out[e.name] = Buffer.from(await zip.bytes(e.name)).toString('latin1').replace('<calcPr fullCalcOnLoad="1"/>', '')
  return out
}

async function same(cs: Copy[]) {
  expect(new Set(await Promise.all(cs.map(digest))).size).toBe(1)
  const files = await Promise.all(cs.map(parts))
  for (const f of files.slice(1)) expect(f).toEqual(files[0])
}

const set = (c: Copy, sheet: number, ...cells: [number, number, string][]) => c.client.call('xlsx.set', sheet, cells.map(([r, col, input]) => ({ r, c: col, input })))
const op = (c: Copy, sheet: number, o: SheetOp) => c.client.call('xlsx.sheetOp', sheet, o)
const bookOp = (c: Copy, o: BookOp) => c.client.call('xlsx.bookOp', o)
const undo = (c: Copy) => c.client.call('xlsx.undo')
const redo = (c: Copy) => c.client.call('xlsx.redo')
/** the formula of a cell, else its value */
async function at(c: Copy, sheet: number, r: number, col: number) {
  const cell = await c.client.call('xlsx.cell', sheet, r, col)
  return cell?.formula ?? cell?.value ?? ''
}

/** steps of Ann's (`EDITS`) of which a change leaves nothing: its header row or its cells are deleted */
const GONE: Record<string, number> = { 'a row deleted above': 1, 'a column deleted before': 1 }

/** what Bob does meanwhile */
const CHANGES: Record<string, (b: Copy) => Promise<unknown>> = {
  'rows above': (b) => op(b, 0, { op: 'insertRows', at: 0, n: 2 }),
  'rows below': (b) => op(b, 0, { op: 'insertRows', at: 30, n: 1 }),
  'rows inside': (b) => op(b, 0, { op: 'insertRows', at: 2, n: 1 }),
  'a column before': (b) => op(b, 0, { op: 'insertCols', at: 0, n: 1 }),
  'a column inside': (b) => op(b, 0, { op: 'insertCols', at: 2, n: 1 }),
  'rows on another sheet': (b) => op(b, 1, { op: 'insertRows', at: 0, n: 1 }),
  'rows deleted elsewhere': (b) => op(b, 0, { op: 'deleteRows', at: 20, n: 3 }),
  'a row deleted above': (b) => op(b, 0, { op: 'deleteRows', at: 0, n: 1 }),
  'a column deleted before': (b) => op(b, 0, { op: 'deleteCols', at: 0, n: 1 }),
  'a sheet added': (b) => bookOp(b, { op: 'add', name: 'New', after: 0 }),
  'the sheet renamed': (b) => bookOp(b, { op: 'rename', index: 0, name: 'Stock list' }),
  'another sheet renamed': (b) => bookOp(b, { op: 'rename', index: 1, name: 'Else' }),
  'a sheet moved': (b) => bookOp(b, { op: 'move', from: 0, to: 2 }),
  'a sheet duplicated': (b) => bookOp(b, { op: 'duplicate', index: 0 }),
  'another sheet deleted': (b) => bookOp(b, { op: 'delete', index: 2 }),
}

/** what a change took of the formats Ann had set by then, and keeps: a row inserted has those of the row above it, a column those of the one to its left */
const TAKEN: Record<string, (b: Copy) => Promise<unknown>> = {
  'rows inside': (b) => b.client.call('xlsx.format', 0, { r0: 2, c0: 0, r1: 2, c1: 1 }, { b: true }),
  'a column inside': (b) => b.client.call('xlsx.format', 0, { r0: 1, c0: 2, r1: 4, c1: 2 }, { b: true }),
}

/** Ann's edits: values, formulas reading what moves, formats and layout */
const EDITS: ((a: Copy) => Promise<unknown>)[] = [
  (a) => set(a, 0, [1, 1, '30'], [3, 0, 'melon']),
  (a) => set(a, 0, [2, 2, '=SUM(B2:B5)+Other!A1'], [8, 0, '=Data!B3*10']),
  (a) => set(a, 1, [0, 1, '=Data!B4']),
  (a) => a.client.call('xlsx.format', 0, { r0: 1, c0: 0, r1: 4, c1: 1 }, { b: true }),
  (a) => op(a, 0, { op: 'colWidth', c0: 1, c1: 2, px: 180 }),
  (a) => op(a, 0, { op: 'rowHeight', r0: 3, r1: 4, px: 40 }),
  (a) => op(a, 0, { op: 'hideRows', a: 4, b: 4, hidden: true }),
  (a) => op(a, 0, { op: 'merge', range: { r0: 6, c0: 0, r1: 7, c1: 1 } }),
  (a) => op(a, 0, { op: 'validate', range: { r0: 1, c0: 0, r1: 4, c1: 0 }, rule: { source: '$B$2:$B$5' } }),
  (a) => op(a, 0, { op: 'freeze', rows: 2, cols: 1 }),
  (a) => op(a, 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 4, c1: 2 } }),
]

async function undoAll(cs: Copy[], c: Copy, n: number) {
  for (let i = 0; i < n; i++) {
    await undo(c)
    await settle(cs)
  }
}

describe('collab xlsx: undo stays through changes of rows, columns and sheets (#432)', () => {
  for (const [name, change] of Object.entries(CHANGES)) {
    test(`${name}: what was done before is taken back where it now is, and made again`, async () => {
      // (what the change alone gives)
      const alone = await room()
      await change(alone.b)
      await TAKEN[name]?.(alone.b)
      await settle(alone.all)

      const { a, b, all } = await room()
      for (const edit of EDITS) {
        await edit(a)
        await settle(all)
      }
      await change(b)
      await settle(all)
      const edited = await digest(a)
      const steps = EDITS.length - (GONE[name] ?? 0)
      // (a step with nothing left leaves when it comes to the top: the rule on the deleted column lies under others)
      expect(getLocalHistory(a.client)).toEqual({ undo: name === 'a column deleted before' ? EDITS.length : steps, redo: 0 })
      await undoAll(all, a, steps)
      // (a sheet duplicated holds what Ann had done by then: only its original is as if she had done nothing)
      if (name === 'a sheet duplicated') for (const [r, c] of [[1, 1], [2, 2], [3, 0], [8, 0]]) expect(await at(a, 0, r, c)).toBe(await at(alone.a, 0, r, c))
      else expect(await digest(a)).toBe(await digest(alone.a))
      expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: steps })
      await same(all)
      for (let i = 0; i < steps; i++) {
        await redo(a)
        await settle(all)
      }
      // (the header row deleted took the filter off, and with it what hid the row hidden by hand: that step's undo found
      // nothing of its own left to take back, and made again it hides the row once more)
      if (name !== 'a row deleted above') expect(await digest(a)).toBe(edited)
      await same(all)
    }, 30_000)
  }

  test('the cells of the issue: two cells typed, a row inserted by the other, both taken back', async () => {
    const { a, b, all } = await room()
    await set(a, 0, [9, 0, 'one'])
    await set(a, 0, [10, 0, 'two'])
    await settle(all)
    await op(b, 0, { op: 'insertRows', at: 0, n: 1 })
    await settle(all)
    await undo(a)
    await settle(all)
    expect([await at(b, 0, 10, 0), await at(b, 0, 11, 0)]).toEqual(['one', ''])
    await undo(a)
    await settle(all)
    expect([await at(b, 0, 10, 0), await at(b, 0, 11, 0)]).toEqual(['', ''])
  })

  test('a formula the change rewrote is still the one the edit left, and the one it brings back follows too', async () => {
    const { a, b, all } = await room()
    await set(a, 0, [1, 3, '=SUM(B3:B4)']) // over =SUM(B2:B5)
    await set(a, 1, [0, 0, '=Data!B2'])
    await settle(all)
    await bookOp(b, { op: 'rename', index: 0, name: 'Stock list' })
    await op(b, 0, { op: 'insertRows', at: 0, n: 1 })
    await settle(all)
    expect(await at(a, 1, 0, 0)).toBe("='Stock list'!B3")
    await undo(a)
    await undo(a)
    await settle(all)
    expect([await at(b, 0, 2, 3), await at(b, 1, 0, 0)]).toEqual(['=SUM(B3:B6)', '1'])
    await redo(a)
    await redo(a)
    await settle(all)
    expect([await at(b, 0, 2, 3), await at(b, 1, 0, 0)]).toEqual(['=SUM(B4:B5)', "='Stock list'!B3"])
    await same(all)
  })

  test('own insert and own rename between the edits: all of it is taken back in turn', async () => {
    const start = await room()
    const { a, all } = await room()
    await set(a, 0, [1, 1, '30'])
    await settle(all)
    await op(a, 0, { op: 'insertRows', at: 0, n: 1 })
    await settle(all)
    await set(a, 0, [3, 1, '20'])
    await settle(all)
    await bookOp(a, { op: 'rename', index: 0, name: 'Renamed' })
    await settle(all)
    await undoAll(all, a, 3)
    await bookOp(start.a, { op: 'rename', index: 0, name: 'Renamed' })
    await settle(start.all)
    expect(await digest(a)).toBe(await digest(start.a))
    await same(all)
  }, 20_000)

  test('what stood in deleted rows or on a deleted sheet leaves the history, the rest stays', async () => {
    const { a, b, all } = await room()
    await set(a, 0, [9, 0, 'stays'])
    await set(a, 0, [20, 0, 'row goes'])
    await set(a, 2, [1, 0, 'sheet goes'])
    await set(a, 0, [21, 0, 'partly'], [30, 0, 'kept'])
    await settle(all)
    await op(b, 0, { op: 'deleteRows', at: 20, n: 2 })
    await settle(all)
    await bookOp(b, { op: 'delete', index: 2 })
    await settle(all)
    // (the two with nothing left lie under a live step, and are counted until they come up)
    expect(getLocalHistory(a.client)).toEqual({ undo: 4, redo: 0 })
    await undo(a)
    await settle(all)
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 1 })
    expect(await at(b, 0, 28, 0)).toBe('')
    await undo(a)
    await settle(all)
    expect(await at(b, 0, 9, 0)).toBe('')
    expect(await undo(a)).toBeNull()
    await same(all)
    // what could be made again follows deletions as well
    await op(b, 0, { op: 'deleteRows', at: 9, n: 1 })
    await settle(all)
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 1 })
    await redo(a)
    await settle(all)
    expect(await at(b, 0, 27, 0)).toBe('kept')
    await same(all)
    // the step on top goes as soon as nothing is left of it: there is nothing to undo, and the button says so
    await set(a, 0, [40, 0, 'goes too'])
    await settle(all)
    await op(b, 0, { op: 'deleteRows', at: 40, n: 1 })
    await op(b, 0, { op: 'deleteRows', at: 27, n: 1 })
    await settle(all)
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 0 })
  })

  test('a cell somebody typed over since stays theirs, also after it moved', async () => {
    const { a, b, all } = await room()
    await set(a, 0, [9, 0, 'mine'], [10, 0, 'mine too'])
    await settle(all)
    await op(b, 0, { op: 'insertRows', at: 0, n: 1 })
    await set(b, 0, [10, 0, 'theirs'])
    await settle(all)
    await undo(a)
    await settle(all)
    expect([await at(a, 0, 10, 0), await at(a, 0, 11, 0)]).toEqual(['theirs', ''])
    await same(all)
  })

  test('a paste and a fill are taken back around the rows put in among them', async () => {
    const { a, b, all } = await room()
    const clip = await a.client.call('xlsx.copy', 0, { r0: 1, c0: 0, r1: 3, c1: 1 })
    await op(a, 0, { op: 'paste', range: { r0: 10, c0: 0, r1: 12, c1: 1 }, cells: clip.cells, from: { sheet: a.client.info.xlsx!.sheets[0].path, r0: 1, c0: 0 } })
    await op(a, 0, { op: 'fill', range: { r0: 15, c0: 0, r1: 18, c1: 0 }, dir: 'down', src: { r0: 1, c0: 0, r1: 1, c1: 0 } })
    await settle(all)
    await op(b, 0, { op: 'insertRows', at: 11, n: 1 })
    await set(b, 0, [11, 0, 'between'])
    await op(b, 0, { op: 'insertRows', at: 18, n: 1 })
    await settle(all)
    await undoAll(all, a, 2)
    for (let r = 10; r < 21; r++) expect(await at(a, 0, r, 0)).toBe(r === 11 ? 'between' : '')
    await same(all)
  })

  test('a sort: moved as a block it is taken back; with rows put in it, the step is left out', async () => {
    for (const [at_, undone] of [[0, true], [3, false]] as const) {
      const { a, b, all } = await room()
      await set(a, 0, [9, 0, 'before'])
      await op(a, 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 4, c1: 2 }, col: 1 })
      await settle(all)
      await op(b, 0, { op: 'insertRows', at: at_, n: 1 })
      await settle(all)
      expect(getLocalHistory(a.client)!.undo).toBe(undone ? 2 : 1)
      await undo(a)
      await settle(all)
      const names = []
      for (let r = 1; r < 7; r++) names.push(await at(a, 0, r, 0))
      expect(names.filter((x) => x && x !== 'name')).toEqual(undone ? ['apple', 'pear', 'plum', 'fig'] : ['pear', 'apple', 'plum', 'fig'])
      if (!undone) expect(await at(a, 0, 10, 0)).toBe('')
      await same(all)
    }
  })

  test('undo and redo cross a structural change on its way, in either order, and every copy ends alike', async () => {
    for (const [annDelay, bobDelay] of [[0, 30], [30, 0]] as const) {
      for (const [name, change] of Object.entries(CHANGES)) {
        let annSlow = 0
        let bobSlow = 0
        const hub = new CollabHub()
        const file = await workbook()
        const a = await join('xlsx', hub, 'Ann', file, 0, () => annSlow)
        const b = await join('xlsx', hub, 'Bob', file, 0, () => bobSlow)
        const all = [a, b]
        await set(a, 0, [1, 1, '30'], [3, 0, 'melon'])
        await set(a, 0, [2, 2, '=SUM(B2:B5)'])
        await settle(all)
        ;[annSlow, bobSlow] = [annDelay, bobDelay]
        const made = change(b)
        await undo(a)
        await undo(a)
        await made
        await settle(all)
        ;[annSlow, bobSlow] = [0, 0]
        await same(all)
        const alone = await room()
        await change(alone.b)
        await settle(alone.all)
        if (name !== 'a sheet duplicated') expect([name, annDelay, await digest(a)]).toEqual([name, annDelay, await digest(alone.a)])
        const made2 = bookOp(b, { op: 'add', name: 'Meanwhile' })
        await redo(a)
        await made2
        await settle(all)
        await same(all)
        for (const c of all) c.collab.close()
      }
    }
  }, 120_000)

  test('a revert from before revision 12 is dropped by a structural change, as it was then', () => {
    const rec = { sheet: 's', range: { r0: 0, c0: 0, r1: 0, c1: 0 }, cells: [{ key: 0, prev: null, next: null }], styles: {} }
    const revert: XOp = { t: 'revert', id: '1.1.x', target: '1.0.x', which: 'prev', rec }
    const insert: XOp = { t: 'sheet', id: '2.1.x', sheet: 's', op: { op: 'insertRows', at: 0, n: 1 }, did: { name: 'S' } }
    expect(transformX(revert, insert)).toBeNull()
    expect(transformX(revert, { t: 'book', id: '2.2.x', op: { op: 'add' } })).toBeNull()
    const moved = transformX({ ...revert, follows: true }, insert) as Extract<XOp, { t: 'revert' }>
    expect(moved.rec!.cells[0].key).toBe(16384)
    // (rec left to each copy's own record, as an old editor sent it: taken back where nothing structural came between)
  })

  test('a revert that names no record takes back nothing made before a structural change, as before', async () => {
    const { a, b, all } = await room()
    let target = ''
    const submit = a.collab.session.submit.bind(a.collab.session)
    await set(a, 0, [9, 0, 'x'])
    await settle(all)
    target = (a.collab.session.context(10).flatMap((e) => e.ops) as XOp[]).find((o) => o.t === 'set')!.id
    await bookOp(b, { op: 'add', name: 'New' })
    await settle(all)
    await submit({ t: 'revert', id: `${target}.old`, target, which: 'prev' } as never)
    await settle(all)
    expect(await at(b, 0, 9, 0)).toBe('x')
    await same(all)
  })
})

/** a seeded random stream in [0, 1) */
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

describe('collab xlsx: an empty cell without a format is no cell (#555)', () => {
  const F5 = { r0: 4, c0: 5, r1: 4, c1: 5 }
  const bold = (c: Copy) => c.client.call('xlsx.format', 0, F5, { b: true })
  /** F5 in the saved file: its value and whether it has a format (bold is the only one there is) */
  const f5 = async (c: Copy) => {
    const [, format, value] = /<c r="F5"( s="\d+")?[^>]*>.*?<t[^>]*>(.*?)<\/t>/.exec((await parts(c))['xl/worksheets/sheet1.xml'])!
    return [value, !!format]
  }
  const joined = async (hub: CollabHub, file: Blob) => {
    const server = await DocumentClient.open(file, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const saved = await server.call('save')
    server.destroy()
    expect(hub.snapshot('r', snap)).toBe(true)
    return join('xlsx', hub, 'Joe', saved, snap.seq)
  }

  test('what is made again in it has the format it has now, also in a copy that joined from a snapshot', async () => {
    const { hub, file, a, b } = await room()
    for (const step of [() => bold(a), () => set(b, 0, [4, 5, 'v9']), () => undo(a), () => undo(b)]) {
      await step()
      await settle([a, b])
    }
    const all = [a, b, await joined(hub, file)]
    await redo(b)
    await settle(all)
    await same(all)
    for (const c of all) expect(await f5(c)).toEqual(['v9', false])
  })

  test('a format somebody gives it meanwhile stays', async () => {
    const { hub, file, a, b } = await room()
    for (const step of [() => set(a, 0, [4, 5, 'v9']), () => undo(a)]) {
      await step()
      await settle([a, b])
    }
    const all = [a, b, await joined(hub, file)]
    await bold(b)
    await settle(all)
    await redo(a)
    await settle(all)
    await same(all)
    for (const c of all) expect(await f5(c)).toEqual(['v9', true])
  })
})

describe('collab xlsx: random edits, undo and structural changes (#432)', () => {
  /** an edit of Ann's (her own rows 0 – 39, columns 0 – 3 of the first two sheets) or a structural change */
  const edit = (rnd: () => number, c: Copy, rules = true): Promise<unknown> => {
    const n = (k: number) => Math.floor(rnd() * k)
    const sheet = n(2)
    const r = n(12)
    const col = n(4)
    const range = { r0: r, c0: col, r1: r + n(3), c1: col + n(2) }
    switch (n(9)) {
      case 0:
        return set(c, sheet, [r, col, `v${n(100)}`], [r + 1 + n(3), n(4), String(n(100))])
      case 1:
        return set(c, sheet, [r, col, `=SUM(A${1 + n(8)}:B${9 + n(8)})+Data!C${1 + n(9)}+Other!A${1 + n(5)}`])
      case 2:
        return c.client.call('xlsx.format', sheet, range, n(2) ? { b: true } : { fill: '#ffcc00' })
      case 3:
        return op(c, sheet, { op: 'colWidth', c0: col, c1: col + n(2), px: 60 + n(100) })
      case 4:
        return op(c, sheet, { op: 'rowHeight', r0: r, r1: r + n(2), px: 25 + n(30) })
      case 5:
        return op(c, sheet, { op: n(2) ? 'merge' : 'unmerge', range })
      case 6:
        // (one rule over part of another: undone one by one, the first is left as it is, with or without a structural change)
        return rules ? op(c, sheet, { op: 'validate', range, rule: { source: `$A$${1 + n(5)}:$A$${6 + n(5)}` } }) : op(c, sheet, { op: 'hideRows', a: r, b: r, hidden: true })
      case 7:
        return op(c, sheet, { op: 'clear', range })
      default:
        return op(c, sheet, { op: 'freeze', rows: n(4), cols: n(3) })
    }
  }
  /** (`copies`: a sheet may be duplicated, which holds what its original held by then) */
  const structural = (rnd: () => number, c: Copy, serial: number, copies = true): Promise<unknown> => {
    const n = (k: number) => Math.floor(rnd() * k)
    const count = c.client.info.xlsx!.sheets.length
    const sheet = n(count)
    switch (n(9)) {
      case 0:
      case 1:
        return op(c, sheet, { op: n(2) ? 'insertRows' : 'insertCols', at: n(10), n: 1 + n(2) })
      case 2:
        return op(c, sheet, { op: n(2) ? 'deleteRows' : 'deleteCols', at: n(12), n: 1 + n(2) })
      case 3:
        return bookOp(c, { op: 'add', name: `N${serial}` })
      case 4:
        return bookOp(c, { op: 'rename', index: sheet, name: `R ${serial}` })
      case 5:
        return bookOp(c, { op: 'move', from: sheet, to: n(count) })
      case 6:
        return copies ? bookOp(c, { op: 'duplicate', index: sheet }) : bookOp(c, { op: 'add' })
      default:
        return count > 2 ? bookOp(c, { op: 'delete', index: sheet }) : op(c, sheet, { op: 'insertRows', at: n(6), n: 1 })
    }
  }
  /** (an edit refused where it is made — cells merged, an array cut — is no edit) */
  const tried = (p: Promise<unknown>) => p.catch(() => {})

  test('undoing all of one editor gives what the structural changes alone give', async () => {
    for (let seed = 1; seed <= Number(process.env.UNDO_SEEDS ?? 25); seed++) {
      const rnd = lcg(seed)
      const { a, b, all } = await room()
      const alone = await room()
      let serial = 0
            for (let i = 0; i < 16; i++) {
        if (rnd() < 0.4) {
          // (the same change in both rooms: a stream of its own, so that they pick alike)
          const s = Math.floor(rnd() * 1e9)
          serial++
          await tried(structural(lcg(s), b, serial, false))
          await tried(structural(lcg(s), alone.b, serial, false))
          await settle(all)
          await settle(alone.all)
        } else {
          const s = Math.floor(rnd() * 1e9)
          await tried(edit(lcg(s), a, false))
          await settle(all)
        }
      }
      while (getLocalHistory(a.client)!.undo) {
        await undo(a)
        await settle(all)
      }
      expect([seed, await digest(a)]).toEqual([seed, await digest(alone.a)])
      await same(all)
      for (const c of [...all, ...alone.all]) c.collab.close()
    }
  }, 600_000)

  /** copies whose messages are delivered one by one in an order the seed picks: a run that fails is made again */
  async function wired(hub: CollabHub, src: Blob, name: string, base = 0): Promise<Copy & { wire: Wire }> {
    const client = await DocumentClient.open(src, { worker: false })
    for (const x of client.info.xlsx!.sheets) await client.call('xlsx.load', x.index)
    const wire = new Wire(hub)
    const collab = startCollab(client, { transport: wire, room: 'r', user: { name }, base })
    return { client, collab, wire }
  }
  const idle = async (cs: Copy[]) => {
    for (let k = 0; k < 3; k++) {
      await new Promise((r) => setImmediate(r))
      await Promise.all(cs.map((c) => c.collab.session.idle()))
    }
  }
  const drain = async (cs: (Copy & { wire: Wire })[]) => {
    await idle(cs)
    for (let k = 0; k < 2000; k++) {
      let moved = false
      for (const c of cs) {
        if (c.wire.deliverUp()) moved = true
        if (c.wire.deliverDown()) moved = true
        await idle(cs)
      }
      if (!moved && cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live')) return
    }
    throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
  }

  test('copies at work at once, one joining from a snapshot: all end alike, and compact gives the same', async () => {
    const from = Number(process.env.UNDO_FROM ?? 1)
    for (let seed = from; seed < from + Number(process.env.UNDO_SEEDS ?? 40); seed++) {
      const rnd = lcg(seed * 7919)
      const hub = new CollabHub()
      const file = await workbook()
      const cs = [await wired(hub, file, 'Ann'), await wired(hub, file, 'Bob')]
      await drain(cs)
      const running: Promise<unknown>[] = []
            let serial = 0
      const step = async () => {
        const i = Math.floor(rnd() * cs.length)
        const c = cs[i]
        const x = rnd()
        const s = Math.floor(rnd() * 1e9)
        if (x < 0.2) {
          running.push(tried(edit(lcg(s), c)))
        } else if (x < 0.29) {
          serial++
          running.push(tried(structural(lcg(s), c, serial)))
        } else if (x < 0.43) {
          running.push(tried(undo(c)))
        } else if (x < 0.5) {
          running.push(tried(redo(c)))
        } else if (x < 0.75) c.wire.deliverUp()
        else c.wire.deliverDown()
        await idle(cs)
      }
      for (let i = 0; i < 30; i++) await step()
      await drain(cs)
      // a server's snapshot, and a copy that joins from it: it holds no record of what was done before
      const server = await DocumentClient.open(file, { worker: false })
      const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
      const saved = await server.call('save')
      server.destroy()
      expect(hub.snapshot('r', snap)).toBe(true)
      cs.push(await wired(hub, saved, 'Joe', snap.seq))
      await drain(cs)
      for (let i = 0; i < 50; i++) await step()
      await drain(cs)
      await Promise.all(running)
      const fresh = await DocumentClient.open(file, { worker: false })
      await compact(fresh, { batches: hub.rooms.get('r')!.log })
      const got = await Promise.all([...cs.map(digest), fresh.direct('collab.digest')])
      expect([seed, ...got]).toEqual([seed, ...got.map(() => got[0])])
      // every record an editor sent is one the check takes
      for (const o of hub.rooms.get('r')!.log.flatMap((x) => x.ops as XOp[])) if (o.t === 'revert' && o.rec) expect([seed, o.rec, readableRecord(o.rec)]).toEqual([seed, o.rec, true])
      await same(cs).catch((e) => {
        console.log('seed', seed)
        throw e
      })
      fresh.destroy()
      for (const c of cs) c.collab.close()
    }
  }, 600_000)
})

describe('collab pptx: undo stays through changes of the slide list (#432)', () => {
  const slides = (c: Copy, o: SlideOp) => c.client.call('pptx.slides', o) as Promise<PresentationMeta>
  /** moves the slide's first shape (to a place of its own for each `n`) */
  const move = (c: Copy, slide: number, n: number) =>
    c.client.call('pptx.slide', slide).then((m) => c.client.call('pptx.shapes', slide, [{ op: 'xfrm', top: (m as { els: { top?: number }[] }).els.find((e) => e.top !== undefined)!.top!, box: { x: n, y: n, w: 200, h: 80 } }]))
  const CHANGES: Record<string, SlideOp> = {
    'a slide added before': { op: 'add', after: -1 },
    'a slide added after': { op: 'add', after: 0 },
    'the slide moved': { op: 'move', from: 0, to: 2 },
    'the slide duplicated': { op: 'duplicate', index: 0 },
    'the slide hidden': { op: 'hide', index: 0, hidden: true },
    'another slide deleted': { op: 'delete', index: 2 },
  }
  for (const [name, change] of Object.entries(CHANGES)) {
    test(`${name}: what was done before is taken back and made again`, async () => {
      const alone = await room('pptx')
      await slides(alone.b, change)
      await settle(alone.all)
      const { a, b, all } = await room('pptx')
      await move(a, 0, 20)
      await move(a, 1, 30)
      await move(a, 0, 5)
      await settle(all)
      await slides(b, change)
      await settle(all)
      const edited = await digest(a)
      expect(await a.client.call('pptx.history')).toEqual({ undo: 3, redo: 0 })
      for (let i = 0; i < 3; i++) await a.client.call('pptx.undo', false)
      await settle(all)
      // (a slide duplicated holds what Ann had done by then: the others are as if she had done nothing)
      if (name !== 'the slide duplicated') expect(await digest(a)).toBe(await digest(alone.a))
      else for (const s of [0, 2]) expect(await a.client.call('pptx.slide', s)).toEqual(await alone.a.client.call('pptx.slide', s))
      for (let i = 0; i < 3; i++) await a.client.call('pptx.undo', true)
      await settle(all)
      expect(await digest(a)).toBe(edited)
      await same(all)
    })
  }

  test('a deleted slide takes its own steps with it, and only those; also on its way', async () => {
    for (const inFlight of [false, true]) {
      let slow = 0
      const hub = new CollabHub()
      const file = await baseOf('pptx')
      const a = await join('pptx', hub, 'Ann', file, 0, () => slow)
      const b = await join('pptx', hub, 'Bob', file)
      const all = [a, b]
      await move(a, 1, 20)
      await move(a, 0, 30)
      await move(a, 1, 5)
      await settle(all)
      if (inFlight) slow = 40
      const made = slides(b, { op: 'delete', index: 1 }).then(() => slides(b, { op: 'add', after: 0 }))
      if (inFlight) await a.client.call('pptx.undo', false)
      await made
      await settle(all)
      if (!inFlight) expect(await a.client.call('pptx.history')).toEqual({ undo: 1, redo: 0 })
      const before = await digest(a)
      await a.client.call('pptx.undo', false)
      await settle(all)
      expect(await digest(a)).not.toBe(before)
      expect(await a.client.call('pptx.undo', false)).toBeNull()
      await settle(all)
      await same(all)
    }
  })

  test('a copy joined from a snapshot takes what is undone after a change of the slide list', async () => {
    const { hub, file, a, b, all } = await room('pptx')
    await move(a, 0, 20)
    await settle(all)
    await slides(b, { op: 'add', after: -1 })
    await settle(all)
    const server = await DocumentClient.open(file, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const saved = await server.call('save')
    server.destroy()
    expect(hub.snapshot('r', snap)).toBe(true)
    const j = await join('pptx', hub, 'Joe', saved, snap.seq)
    await a.client.call('pptx.undo', false)
    await settle([...all, j])
    await same([...all, j])
  })
})
