/** what follows cells when they move, in a room of two (#1224 #1233 #1234 #1235 #1294) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, unzip } from './xlsx-builder'
import { sales } from './xlsx-sales'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function settle(cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('xlsx.load', 0)
  await client.call('xlsx.load', 1)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
  await settle([collab])
  return { client, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

/** what the copies must agree on: cells and formulas of both sheets, and where the saved file has the table */
async function state({ client }: Copy) {
  const out: string[] = []
  for (const sheet of [0, 1]) {
    const blk = await client.call('xlsx.block', sheet, 0, 60)
    for (const row of blk.rows)
      for (const [c, shown] of row.cells) {
        const d = await client.call('xlsx.cell', sheet, row.r, c)
        if (shown || d?.formula) out.push(`${sheet}!${row.r},${c}:${shown}:${d?.formula ?? ''}`)
      }
  }
  const zip = await unzip(await client.call('save'))
  const table = await zip.text('xl/tables/table1.xml')
  out.push(/ ref="([^"]*)"/.exec(table)![1])
  for (const n of [1, 2]) {
    const sheet = await zip.text(`xl/worksheets/sheet${n}.xml`)
    const rp = `xl/worksheets/_rels/sheet${n}.xml.rels`
    const rels = zip.has(rp) ? await zip.text(rp) : ''
    out.push(`sheet${n}:${rels.includes('table1.xml')}:${(sheet.match(/<tablePart /g) ?? []).length}`)
    out.push(...[...sheet.matchAll(/<(?:conditionalFormatting|dataValidation) [^>]*>/g)].map((m) => m[0]))
  }
  return out
}

async function same(copies: Copy[]) {
  await settle(copies.map((c) => c.collab))
  const states = []
  for (const c of copies) states.push(await state(c))
  for (const s of states.slice(1)) expect(s).toEqual(states[0])
  return states[0]
}

async function two(spec = sales()) {
  const hub = new CollabHub()
  const src = await book(spec)
  return { a: await join(hub, 'A', src), b: await join(hub, 'B', src) }
}

const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
async function cutPaste(c: Copy, src: string, to: string, from = 0, sheet = from) {
  const clip = (await c.client.call('xlsx.copy', from, range(src), true)) as XlsxClip
  const [d, g] = [range(to), clip.range]
  const op: SheetOp = { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
  await c.client.call('xlsx.sheetOp', sheet, op)
}

describe('a table cut and pasted in a room', () => {
  for (const [name, to, sheet, ref] of [['on its sheet', 'H1', 0, 'H1:K6'], ['one row down', 'A2', 0, 'A2:D7'], ['to another sheet', 'B3', 1, 'B3:E8']] as const)
    test(`${name}: both copies have it, and the shared Undo and Redo`, async () => {
      const r = await two()
      const start = await same([r.a, r.b])
      await cutPaste(r.a, 'A1:D6', to, 0, sheet)
      const moved = await same([r.a, r.b])
      expect(moved).not.toEqual(start)
      expect(moved).toContain(ref)
      expect(moved).toContain(sheet ? 'sheet2:true:1' : 'sheet1:true:1')
      await r.a.client.call('xlsx.undo')
      expect(await same([r.a, r.b])).toEqual(start)
      await r.a.client.call('xlsx.redo')
      expect(await same([r.a, r.b])).toEqual(moved)
      await r.a.client.call('xlsx.undo')
      expect(await same([r.a, r.b])).toEqual(start)
    }, 30000)

  test('while the other types into a row of it that is inserted', async () => {
    const r = await two()
    await Promise.all([cutPaste(r.a, 'A1:D6', 'B3', 0, 1), r.b.client.call('xlsx.set', 0, [{ ...at('H1'), input: 'x' }])])
    await same([r.a, r.b])
  }, 30000)
})

/** the header cells of the table and what its columns are called, which are to be the same */
async function header({ client }: Copy) {
  const zip = await unzip(await client.call('save'))
  const xml = await zip.text('xl/tables/table1.xml')
  const g = range(/ ref="([^"]*)"/.exec(xml)![1])
  const names = [...xml.matchAll(/<tableColumn [^>]*?name="([^"]*)"/g)].map((m) => m[1])
  const rels = 'xl/worksheets/_rels/sheet1.xml.rels'
  const sheet = zip.has(rels) && (await zip.text(rels)).includes('table1.xml') ? 0 : 1
  const cells = []
  for (let i = 0; i < names.length; i++) cells.push(String((await client.call('xlsx.block', sheet, g.r0, g.r0 + 1)).rows[0]?.cells.find((x) => x[0] === g.c0 + i)?.[1] ?? ''))
  expect(cells).toEqual(names)
  return { at: `${sheet}:${g.r0},${g.c0}`, names: names.join() }
}
const kept = 'Item,Qty,Price,Amount'
const sortRows = (c: Copy) => c.client.call('xlsx.sheetOp', 0, { op: 'sort', range: range('A2:D6'), col: 0 })

describe('a cut table and what somebody else does meanwhile: its header cells say its columns', () => {
  const others: [string, (b: Copy) => Promise<unknown>][] = [
    ['sorts its rows', sortRows],
    ['inserts a row inside', (b) => b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 3, n: 1 })],
    ['deletes a row inside', (b) => b.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 3, n: 1 })],
    ['deletes the sheet cut to', (b) => b.client.call('xlsx.bookOp', { op: 'delete', index: 1 })],
    ['merges cells where it goes', (b) => b.client.call('xlsx.sheetOp', 0, { op: 'merge', range: range('H2:I2') })],
  ]
  for (const [what, does] of others)
    for (const first of [true, false])
      test(`another ${what}, ${first ? 'before' : 'after'} the cut arrives; Undo and Redo`, async () => {
        const { a, b } = await two()
        const cut = () => cutPaste(a, 'A1:D6', what.includes('sheet') ? 'B3' : 'H1', 0, what.includes('sheet') ? 1 : 0)
        await Promise.all(first ? [does(b), cut()] : [cut(), does(b)])
        await settle([a.collab, b.collab])
        for (const step of [undefined, 'xlsx.undo', 'xlsx.redo'] as const) {
          if (step) await a.client.call(step)
          await settle([a.collab, b.collab])
          for (const c of [a, b]) expect((await header(c)).names).toBe(kept)
        }
      }, 30000)

  test('a column renamed where the table was cut to stays renamed when the cut is taken back', async () => {
    const { a, b } = await two()
    await cutPaste(a, 'A1:D6', 'H1')
    await same([a, b])
    await b.client.call('xlsx.set', 0, [{ ...at('I1'), input: 'Count' }])
    await same([a, b])
    await a.client.call('xlsx.undo')
    await same([a, b])
    expect(await header(b)).toEqual({ at: '0:0,0', names: 'Item,Count,Price,Amount' })
    expect((await b.client.call('xlsx.cell', 1, 0, 0))?.value).toBe('1000')
  }, 30000)

  test('two cut the same table at once and both take it back: it is over its data again', async () => {
    const { a, b } = await two()
    await Promise.all([cutPaste(a, 'A1:D6', 'H1'), cutPaste(b, 'A1:D6', 'M10')])
    await same([a, b])
    expect((await header(a)).at).toBe('0:0,7')
    for (const c of [a, b]) {
      await c.client.call('xlsx.undo')
      await same([a, b])
    }
    expect(await header(b)).toEqual({ at: '0:0,0', names: kept })
    expect((await b.client.call('xlsx.cell', 1, 0, 0))?.value).toBe('1000')
  }, 30000)
})

describe('a row inserted into a table in a room', () => {
  test('both copies fill the calculated column, and its Undo takes the row out again', async () => {
    const r = await two()
    const start = await same([r.a, r.b])
    await r.a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 3, n: 2 })
    const after = await same([r.a, r.b])
    expect(after.join()).toContain('0!4,3:0:=Sales[')
    await r.a.client.call('xlsx.undo')
    expect(await same([r.a, r.b])).toEqual(start)
    await r.a.client.call('xlsx.redo')
    expect(await same([r.a, r.b])).toEqual(after)
  }, 30000)

  test('Tab in the last cell of a table with a totals row', async () => {
    const r = await two(sales({ totals: true }))
    await r.a.client.call('xlsx.addRow', 0, 'Sales')
    const s = await same([r.a, r.b])
    expect(s.join()).toContain('0!6,3:0:=Sales[')
  }, 30000)
})

describe('a sort in a room', () => {
  test('a formula typed meanwhile into a row that is sorted keeps what it reads of another sheet', async () => {
    const r = await two()
    await Promise.all([
      r.a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: range('A2:E6'), col: 0 }),
      r.b.client.call('xlsx.set', 0, [{ ...at('E2'), input: '=Summary!C1&A2' }]),
    ])
    const s = await same([r.a, r.b])
    expect(s.join()).toContain('0!5,4:bagpen:=Summary!C1&A6')
  }, 30000)
})

describe('a row inserted below a range with rules in a room', () => {
  test('both copies grow them, and Undo takes the row and the growth back', async () => {
    const r = await two(sales({ more: '<dataValidations count="1"><dataValidation type="list" sqref="H2:H6"><formula1>"a,b"</formula1></dataValidation></dataValidations>' }))
    const start = await same([r.a, r.b])
    await r.a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 6, n: 1 })
    expect((await same([r.a, r.b])).join()).toContain('sqref="H2:H7"')
    await r.a.client.call('xlsx.undo')
    expect(await same([r.a, r.b])).toEqual(start)
  }, 30000)
})

test('a whole column cut in a room: what names it follows in both copies, and back with Undo', async () => {
  const { a, b } = await two()
  await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('H1'), cells: [[[2, 'SUM(B:B)', 0, 'SUM(B:B)']]], from: { sheet: 'xl/worksheets/sheet1.xml', r0: 0, c0: 7 } })
  await same([a, b])
  const clip = (await a.client.call('xlsx.copy', 0, range('B1:B1048576'), true)) as XlsxClip
  await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('J1:J1048576'), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 1 }, moved: true, clears: true })
  await same([a, b])
  expect((await b.client.call('xlsx.cell', 0, 0, 7))?.formula).toBe('=SUM(J:J)')
  await a.client.call('xlsx.undo')
  await same([a, b])
  expect((await b.client.call('xlsx.cell', 0, 0, 7))?.formula).toBe('=SUM(B:B)')
})
