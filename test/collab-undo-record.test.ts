/**
 * The records of a shared undo (#432): followed through many changes at once as through one after the other, and read
 * from a peer without trusting it.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { OPS_REV } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { transformX, type XOp } from '../src/collab/xlsx-ops'
import { DocumentClient } from '../src/core/worker/client'
import { baseOf, prepareOf } from './collab-fuzz-lib'
import { book, rows } from './xlsx-builder'
import { readableRec, type PRec } from '../src/collab/pptx-ops'
import { followAll, followRecord, lives, readableRecord, type SheetChange } from '../src/collab/xlsx-record'
import type { XRec } from '../src/core/xlsx/editor'
import { packRuns } from '../src/core/xlsx/editor'
import type { Range } from '../src/core/xlsx/types'
import { MAX_COL, T_NUM, T_STR } from '../src/core/xlsx/workbook'

const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

const PATHS = ['p0', 'p1', 'p2']
const NAMES = ['Data', 'Other', 'My Sheet', 'A1', 'Sum', "It's", 'Löng', 'R1C1', 'TRUE']

function random(seed: number) {
  const rnd = lcg(seed)
  const n = (k: number) => Math.floor(rnd() * k)
  const pick = <T>(a: readonly T[]) => a[n(a.length)]
  const col = () => String.fromCharCode(65 + n(8))
  const cellRef = () => `${n(4) ? '' : '$'}${col()}${n(4) ? '' : '$'}${1 + n(30)}`
  const sheetRef = (name: string) => (/^[A-Za-zö]+$/.test(name) && !/^(A1|R1C1|TRUE)$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`)
  const q = () => (n(3) ? '' : `${sheetRef(pick(NAMES.slice(0, 3)))}!`)
  const term = (): string =>
    pick([
      () => q() + cellRef(),
      () => q() + cellRef(),
      () => `${q()}${cellRef()}:${cellRef()}`,
      () => `SUM(${q()}${col()}:${col()})`,
      () => `SUM(${q()}${1 + n(20)}:${1 + n(30)})`,
      () => `SUM('Data:My Sheet'!${cellRef()})`,
      () => `${sheetRef(pick(NAMES.slice(0, 3)))}!Total`,
      () => `${sheetRef(pick(NAMES.slice(0, 3)))}!#REF!`,
      () => `${q()}${cellRef()}#`,
      () => 'SUM(T1[Qty])+T2[[#This Row],[Price]]+[@Qty]',
      () => '"A1 and Data!B2"',
      () => `LET(x,${cellRef()},x*2)`,
      () => `${q()}XFD1048576`,
      () => `SUM(${cellRef()}:${cellRef()} ${cellRef()}:${cellRef()})`,
    ])()
  const formula = () => Array.from({ length: 1 + n(3) }, term).join('+')
  const key = () => n(30) * MAX_COL + n(8)
  const range = (): Range => {
    const r0 = n(30)
    const c0 = n(8)
    return { r0, c0, r1: r0 + n(6), c1: c0 + n(3) }
  }
  const some = <T>(make: () => T, max = 4) => Array.from({ length: n(max) }, make)
  const names = ['Data', 'Other', 'My Sheet']
  const changes: SheetChange[] = []
  const dropped = new Set<string>()
  const many = 2 + n(n(4) ? 12 : 60)
  for (let i = 0; i < many; i++) {
    const s = n(3)
    const what = n(12)
    if (dropped.has(PATHS[s])) continue
    if (what < 9) {
      const axis = n(2) ? ('row' as const) : ('col' as const)
      const by = what < 5 ? 1 + n(3) : -(1 + n(3))
      const renames = by < 0 && axis === 'col' && !n(5) ? [{ table: 'T1', from: 'Qty', to: null, sheet: PATHS[s], area: range() }] : undefined
      // (now and then far enough to push things off the sheet)
      changes.push({ kind: 'shift', path: PATHS[s], name: names[s], axis, at: n(20), n: n(30) ? by : axis === 'row' ? 1_048_560 : 16_380, ...(renames ? { renames } : {}) })
    } else if (what < 11) {
      const to = pick(NAMES)
      if (names.includes(to)) continue
      changes.push({ kind: 'rename', path: PATHS[s], name: names[s], to })
      names[s] = to
    } else if (s && !n(2)) {
      changes.push({ kind: 'drop', path: PATHS[s], name: names[s], order: [...names], tables: n(2) ? ['T2'] : [] })
      dropped.add(PATHS[s])
    }
  }
  const value = (f?: string) => (n(3) ? (f && !n(3) ? ([T_STR, n(5) ? '=' + f : '=' + formula(), 0] as const) : ([T_NUM, n(100), 0] as const)) : null)
  const cells = (): XRec['cells'] =>
    some(() => {
      const prevF = n(2) ? formula() : undefined
      const nextF = n(2) ? formula() : undefined
      return { key: key(), prev: value(prevF) as XRec['cells'][number]['prev'], next: value(nextF) as XRec['cells'][number]['next'], ...(prevF ? { prevF } : {}), ...(nextF ? { nextF } : {}), ...(n(12) ? {} : { prevA: range() }) }
    }, 12)
  const pairs = () => some((): [number, string] => [key(), formula()])
  const keys = some(key, 30).sort((a, b) => a - b)
  const rule = () => ({ ranges: [range()], a: { type: 'list' }, f1: formula() })
  const x: XRec = { sheet: 'p0', range: range(), styles: {}, cells: n(5) ? cells() : [] }
  if (!n(3)) x.others = some(() => ({ sheet: pick(PATHS), key: key(), prev: formula(), next: formula() }))
  if (!n(4)) x.sort = { order: [0, 1], before: pairs(), after: pairs() }
  if (!n(3) && keys.length) x.restyle = { keys: packRuns(keys), before: packRuns(keys.map(() => n(3) - 1)), after: packRuns(keys.map(() => n(3))) }
  if (!n(3)) x.lay = { ...(n(2) ? { rows: some(() => ({ r: n(30), before: null, after: { ht: 1 + n(30) } })) } : {}), ...(n(3) ? {} : { cols: some(() => ({ min: n(5), max: 5 + n(5), before: null, after: { w: n(90) } })) }), ...(n(3) ? {} : { merges: { gone: some(range), made: some(range) } }), ...(n(4) ? {} : { frozen: { before: { rows: n(5), cols: n(3) }, after: { rows: n(5), cols: n(3) } } }) }
  if (!n(5)) x.rules = some(() => ({ sheet: pick(PATHS), range: range(), before: some(rule, 2), after: some(rule, 3) }))
  if (!n(6)) x.cm = { before: some((): [string, null] => ['a', null]), after: [['b', { id: 'b', author: { name: 'Ann' }, time: '', text: 't', at: { sheet: pick(PATHS), r: n(30), c: n(8) } }]] }
  if (!n(9)) x.renamed = [{ table: pick(['T1', 'T2']), from: 'a', to: 'b', sheet: pick(PATHS), area: range() }]
  if (!n(9)) x.moved = { kind: 'move', from: pick(PATHS), to: pick(PATHS), range: range(), dr: n(5), dc: n(3) }
  return { x, changes }
}

const plain = (v: unknown) => JSON.parse(JSON.stringify(v))

describe('a record followed through many changes at once (#432)', () => {
  test('is what following one change after the other gives', () => {
    const from = Number(process.env.RECORD_FROM ?? 1)
    let kept = 0
    for (let seed = from; seed < from + Number(process.env.RECORD_SEEDS ?? 3000); seed++) {
      const { x, changes } = random(seed)
      const was = JSON.stringify(x)
      let one: XRec | null = x
      for (const c of changes) one = one && followRecord(one, c)
      if (changes.length < 2) continue
      const all = followAll(x, changes)
      expect([seed, plain(all)]).toEqual([seed, plain(one)])
      expect([seed, JSON.stringify(x)]).toEqual([seed, was])
      // and the quick look never says otherwise
      const said = lives(x, changes)
      if (said !== undefined) expect([seed, said]).toEqual([seed, one !== null])
      if (one) kept++
    }
    expect(kept).toBeGreaterThan(Number(process.env.RECORD_SEEDS ?? 3000) / 5)
  }, 600_000)
})

// ---------------------------------------------------------------- what a peer may send

type Format = 'xlsx' | 'pptx'
type Copy = { client: DocumentClient; collab: Collab }
type Sent = { t: 'revert'; id: string; target: string; which: string; follows?: unknown; block?: unknown; rec?: unknown }

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const workbook = () => book({ sheets: [{ name: 'Data', rows: rows([['name', 'qty', 'double'], ['apple', 3, { f: 'B2*2', v: 6 }], ['pear', 2, { f: 'B3*2', v: 4 }]]) }] })
const digest = (c: Copy) => c.client.direct('collab.digest')

async function settle(cs: Copy[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(1)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

/** a room with two editors and a peer that says what it likes */
async function room(format: Format) {
  const hub = new CollabHub()
  const file = format === 'xlsx' ? await workbook() : await baseOf('pptx')
  const join = async (name: string): Promise<Copy> => {
    const client = await DocumentClient.open(file, { worker: false })
    await prepareOf(format, client)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, 0), room: 'r', user: { name } })
    for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(2)
    expect([name, collab.status, collab.session.error]).toEqual([name, 'live', undefined])
    return { client, collab }
  }
  const all = [await join('Ann'), await join('Bob')]
  await settle(all)
  const conn = hub.connect(() => {})
  conn.receive({ t: 'hello', room: 'r', user: { name: 'Eve' }, rev: OPS_REV })
  await settle(all)
  let sent = 0
  const log = () => hub.rooms.get('r')!.log
  /** sends `op`, made before the last `behind` batches */
  const send = (op: object, behind = 0) => conn.receive({ t: 'ops', id: `eve-${++sent}`, base: hub.rooms.get('r')!.seq - behind, ops: [{ ...op, id: `9.${sent}.abcd` }] })
  /** both editors live and alike, and so is one that joins now and replays everything, and `compact` */
  const sound = async () => {
    await settle(all)
    const joe = await join('Joe')
    await settle([...all, joe])
    const fresh = await DocumentClient.open(file, { worker: false })
    await compact(fresh, { batches: log() })
    const got = await Promise.all([...all, joe].map(digest))
    expect(got).toEqual(got.map(() => got[0]))
    expect(await fresh.direct('collab.digest')).toBe(got[0])
    fresh.destroy()
    for (const c of [...all, joe]) c.collab.close()
  }
  return { a: all[0], b: all[1], all, log, send, sound }
}

/** edits of every kind that leaves a record, taken back and made again: the reverts that went to the room */
async function reverts(format: Format): Promise<Sent[]> {
  const { a, all, log } = await room(format)
  const call = a.client.call.bind(a.client) as (...args: unknown[]) => Promise<unknown>
  const range = { r0: 1, c0: 0, r1: 2, c1: 1 }
  const edits: unknown[][] =
    format === 'xlsx'
      ? [
          ['xlsx.set', 0, [{ r: 1, c: 1, input: '9' }, { r: 3, c: 0, input: '=SUM(B2:B3)' }]],
          ['xlsx.format', 0, range, { b: true }],
          ['xlsx.sheetOp', 0, { op: 'colWidth', c0: 1, c1: 2, px: 150 }],
          ['xlsx.sheetOp', 0, { op: 'rowHeight', r0: 1, r1: 2, px: 40 }],
          ['xlsx.sheetOp', 0, { op: 'validate', range, rule: { source: '$A$2:$A$3' } }],
          ['xlsx.sheetOp', 0, { op: 'merge', range }],
          ['xlsx.sheetOp', 0, { op: 'freeze', rows: 1, cols: 1 }],
          ['xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 2, c1: 2 } }],
          ['xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 2, c1: 2 }, col: 0, desc: true }],
          ['comments.set', 'c1', { id: 'c1', author: { name: 'Ann' }, time: '2026-01-01T00:00:00Z', text: 'why?', at: { sheet: a.client.info.xlsx?.sheets[0].path, r: 1, c: 1 } }],
        ]
      : [
          ['pptx.shapes', 0, [{ op: 'fill', top: 0, color: 'ff0000' }]],
          ['pptx.shapes', 0, [{ op: 'duplicate', tops: [0] }]],
          ['pptx.shapes', 0, [{ op: 'order', top: 0, to: 'front' }]],
        ]
  for (const [method, ...args] of edits) {
    await call(method as string, ...args).catch(() => {})
    await settle(all)
  }
  for (const which of [false, true])
    for (let i = 0; i < edits.length; i++) {
      await call(`${format}.${format === 'xlsx' ? (which ? 'redo' : 'undo') : 'undo'}`, ...(format === 'pptx' ? [which] : []))
      await settle(all)
    }
  const out = log().flatMap((b) => (b.ops as Sent[]).filter((o) => o.t === 'revert' && o.rec))
  // (what an editor says it takes back is what the check takes: else its undo would come to nothing)
  for (const o of out) expect([o.rec, format === 'xlsx' ? readableRecord(o.rec) : readableRec(o.rec as PRec)]).toEqual([o.rec, true])
  for (const c of all) c.collab.close()
  return out
}

/** a change of the sheet or slide list or of rows, which a revert sent from before it has to cross */
const restructure = (format: Format, c: Copy, n: number) =>
  format === 'xlsx'
    ? n % 3 === 2
      ? c.client.call('xlsx.bookOp', { op: 'rename', index: 0, name: `Data ${n}` })
      : c.client.call('xlsx.sheetOp', 0, { op: n % 2 ? 'deleteRows' : 'insertRows', at: 1 + (n % 3), n: 1 })
    : c.client.call('pptx.slides', n % 2 ? { op: 'delete', index: 0 } : { op: 'add', after: -1 })

/** `v` with a few things in it dropped, retyped or made large */
function damaged(v: unknown, rnd: () => number): unknown {
  const n = (k: number) => Math.floor(rnd() * k)
  const junk = () => [null, 0, -1, 5, 1.5, 3e7, 1e300, 'x', '', '=', true, [], {}, [null], [0, 1, 3e7], { r0: 0 }, undefined][n(17)]
  const copy = JSON.parse(JSON.stringify(v))
  for (let hits = 1 + n(3); hits; hits--) {
    // (a walk down from the top, stopping somewhere)
    let at = copy
    for (;;) {
      const keys = Object.keys(at)
      if (!keys.length) break
      const k = keys[n(keys.length)]
      const x = at[k]
      if (x && typeof x === 'object' && n(3)) {
        at = x
        continue
      }
      const how = n(6)
      if (how === 0) delete at[k]
      else if (how === 1 && typeof x === 'number') at[k] = x * 1e6 + 1
      else if (how === 2 && typeof x === 'string') at[k] = x.repeat(x.length < 10_000 ? 1000 : 2)
      else if (how === 3 && Array.isArray(x)) x.push(...x, junk())
      else at[k] = junk()
      break
    }
  }
  return copy
}

describe('a revert as a peer may send it (#432)', () => {
  const BAD: Record<Format, [string, (rec: Record<string, unknown>) => unknown][]> = {
    xlsx: [
      ['nothing in it', () => ({})],
      ['no range', (r) => ({ sheet: r.sheet, cells: [], styles: {} })],
      ['no cells', (r) => ({ sheet: r.sheet, range: r.range, styles: {} })],
      ['a number', () => 5],
      ['formats of thirty million cells in three numbers', (r) => ({ ...r, restyle: { keys: [0, 1, 3e7], before: [0, 0, 3e7], after: [1, 0, 3e7] } })],
      ['a formula that is no text', (r) => ({ ...r, cells: [{ key: 0, prev: null, next: null, prevF: 5 }] })],
      ['a validation without cells', (r) => ({ ...r, rules: [{ sheet: r.sheet, before: [{}], after: [] }] })],
      ['a comment on a word', (r) => ({ ...r, cm: { before: [['c', { id: 'c', author: { name: 'E' }, time: '', text: '', at: 'here' }]], after: [] } })],
      ['a comment on a row that is none', (r) => ({ ...r, cm: { before: [], after: [['c', { id: 'c', author: { name: 'E' }, time: '', text: '', at: { sheet: r.sheet, r: { valueOf: null, toString: null }, c: 0 } }]] } })],
      ['a comment on a row that is none, and on a slide', (r) => ({ ...r, cm: { before: [], after: [['c', { id: 'c', author: { name: 'E' }, time: '', text: '', at: { sheet: r.sheet, r: { valueOf: null, toString: null }, c: 0, slide: 's', x: 0, y: 0 } }]] } })],
      ['rows of a layout that are none', (r) => ({ ...r, lay: { rows: [null] } })],
    ],
    pptx: [
      ['nothing in it', () => ({})],
      ['a shape that is none', (r) => ({ path: r.path, shapes: [null] })],
      ['a number', () => 5],
      ['a background that is a number', (r) => ({ path: r.path, shapes: [], bg: { before: 5, after: {} } })],
    ],
  }
  for (const format of ['xlsx', 'pptx'] as const)
    test(`${format}: a record that is none, across a structural change, changes nothing and stops nobody`, async () => {
      const [real] = await reverts(format)
      const { b, all, send, sound } = await room(format)
      const before = process.memoryUsage().rss
      let n = 0
      for (const [, bad] of BAD[format]) {
        await restructure(format, b, n++)
        await settle(all)
        const want = await digest(b)
        send({ ...real, follows: true, rec: bad(real.rec as Record<string, unknown>) }, 1)
        send({ ...real, follows: 'yes', block: 'yes', rec: bad(real.rec as Record<string, unknown>) })
        await settle(all)
        expect(await digest(b)).toBe(want)
      }
      // (and one that says nothing of what it takes back)
      await restructure(format, b, n)
      send({ ...real, follows: true, rec: undefined }, 1)
      await sound()
      expect(process.memoryUsage().rss - before).toBeLessThan(600e6)
    }, 60_000)

  for (const format of ['xlsx', 'pptx'] as const)
    test(`${format}: records damaged at random, across structural changes, leave every copy live and alike`, async () => {
      const real = await reverts(format)
      expect(real.length).toBeGreaterThan(format === 'xlsx' ? 10 : 3)
      const from = Number(process.env.DAMAGE_FROM ?? 1)
      for (let seed = from; seed < from + Number(process.env.DAMAGE_SEEDS ?? 3); seed++) {
        const rnd = lcg(seed)
        const { b, all, send, sound } = await room(format)
        for (let i = 0; i < 40; i++) {
          const op = real[Math.floor(rnd() * real.length)]
          if (i % 2 === 0) {
            await restructure(format, b, i / 2)
            await settle(all)
          }
          // (mostly the record; now and then what says how to follow it)
          const sent = rnd() < 0.9 ? { ...op, rec: damaged(op.rec, rnd) } : { ...op, follows: damaged([op.follows], rnd), block: damaged([op.block ?? 0], rnd) }
          send(sent, i % 2 === 0 ? 1 : 0)
          await settle(all).catch((e) => {
            throw new Error(`seed ${seed}, step ${i}: ${JSON.stringify(sent).slice(0, 2000)}\n${e}`)
          })
        }
        await sound()
      }
    }, 600_000)

  test('what a structural change found, when it is not that, moves nothing', () => {
    const revert = { t: 'revert', id: '1.2.a', target: '1.1.a', which: 'prev', follows: true, rec: { sheet: 'p0', range: { r0: 0, c0: 0, r1: 0, c1: 0 }, styles: {}, cells: [{ key: 0, prev: null, next: null }] } } as XOp
    for (const did of [{ name: 'Data', order: ['Data'], tables: 5 }, { name: 'Data', order: 'Data', tables: [] }, { name: 5 }, 5])
      expect(transformX(revert, { t: 'book', id: '2.1.a', op: { op: 'delete', path: 'p0' }, did } as unknown as XOp)).toBe(revert)
  })
})
