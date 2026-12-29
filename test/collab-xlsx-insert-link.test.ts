/** #413: links put in and typed in a shared room: the same in every copy, on the cells they were meant for */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book, rows, unzip } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const file = () => book({ sheets: [{ name: 'Data', rows: rows([['c', 3], ['a', 1], ['b', 2]]) }, { name: 'Other', rows: rows([['x']]) }] })

async function open(hub: CollabHub, name: string) {
  const client = await DocumentClient.open(await file(), { worker: false, name: 'a.xlsx' })
  const transport = new MemoryTransport(hub, () => 1)
  const collab = startCollab(client, { transport, room: 'x', user: { name } })
  return { client, transport, collab }
}
async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    const queues = cs.map((c) => c.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.session.idle() === queues[k]) && cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
/** the cells of the first five rows: text, format and link of each */
const state = async (client: DocumentClient) => {
  await client.call('xlsx.load', 0)
  const wb = (client as any).engine.xlsx
  while (!wb.sheetsData.get(0)?.done) await sleep(2)
  const block = await client.call('xlsx.block', 0, 0, 5)
  const xfs = wb.styles.xfs
  const out: Record<string, string> = {}
  for (const row of block!.rows) for (const [c, text, st] of row.cells) out[`${row.r},${c}`] = `${text} ${xfs[st as number].css.textDecoration ?? '-'}`
  for (let r = 0; r < 5; r++)
    for (let c = 0; c < 3; c++) {
      const l = (await client.call('xlsx.cell', 0, r, c))?.links?.find((x) => x.from === 'file')
      if (l) out[`${r},${c}`] = `${out[`${r},${c}`]} ${l.href ?? l.location}`
    }
  return out
}
type C = DocumentClient
const cellAt = (r: number, c = 0) => ({ r0: r, c0: c, r1: r, c1: c })
const put = (x: C, r: number, to = 'https://site.test') => x.call('xlsx.sheetOp', 0, { op: 'link', range: cellAt(r), link: { to } })
const typed = (x: C, r: number, c: number, input: string) => x.call('xlsx.set', 0, [{ r, c, input, link: true }])

/** what two do at once, and what is on the sheet then where that does not hang on who was first */
const pairs: Record<string, [(a: C) => Promise<unknown>, (b: C) => Promise<unknown>, string?]> = {
  'a link and a row inserted above it': [(a) => put(a, 1), (b) => b.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }), 'a underline https://site.test'],
  'a link and a sort that moves its row': [(a) => put(a, 1), (b) => b.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 1 }, col: 0 }), 'a underline https://site.test'],
  'a link and another on the same cell': [(a) => put(a, 1), (b) => put(b, 1, 'https://other.test')],
  'a link and text typed over the cell': [(a) => put(a, 1), (b) => typed(b, 1, 0, 'new'), 'new underline https://site.test'],
  'an address typed and a format given elsewhere': [(a) => typed(a, 3, 0, 'www.site.test'), (b) => b.call('xlsx.format', 0, cellAt(0), { color: '#ff0000' }), 'www.site.test underline https://www.site.test'],
  'a link taken off and the cell cleared': [(a) => a.call('xlsx.sheetOp', 0, { op: 'link', range: cellAt(1), link: null }), (b) => b.call('xlsx.sheetOp', 0, { op: 'clear', range: cellAt(1) })],
  // (the second merge takes the first one apart, whose last row the link is on)
  'a link on merged cells and a merge past it that takes them apart': [(a) => a.call('xlsx.sheetOp', 0, { op: 'link', range: { r0: 2, c0: 0, r1: 2, c1: 1 }, link: { to: 'https://site.test' } }), (b) => b.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 0, c0: 2, r1: 1, c1: 2 } })],
  'a link to a sheet and that sheet renamed': [(a) => a.call('xlsx.sheetOp', 0, { op: 'link', range: cellAt(1), link: { at: 'Other!A1' } }), (b) => b.call('xlsx.bookOp', { op: 'rename', index: 1, name: 'New' }), 'a underline New!A1'],
}
for (const [name, [one, two, want]] of Object.entries(pairs))
  for (const first of [0, 1])
    test(`${name}, ${first ? 'the second' : 'the first'} heard of first; the first undone; saved`, async () => {
      const hub = new CollabHub()
      const a = await open(hub, 'Ann')
      const b = await open(hub, 'Bo')
      await settle([a.collab, b.collab])
      if (name.includes('taken off')) {
        await put(a.client, 1)
        await settle([a.collab, b.collab])
      }
      if (name.includes('merged cells')) {
        await a.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 1, c0: 1, r1: 2, c1: 2 } })
        await settle([a.collab, b.collab])
      }
      const before = await state(a.client)
      const order = first ? [b, a] : [a, b]
      // (neither has the other's yet: the hub takes the one sent first first)
      await Promise.all(order.map((x) => (x === a ? one(a.client) : two(b.client))))
      await settle([a.collab, b.collab])
      const now = await state(a.client)
      expect(await state(b.client)).toEqual(now)
      if (want) expect(Object.values(now)).toContain(want)
      const xml = async (c: C) => (await unzip((await c.call('save')) as Blob)).text('xl/worksheets/sheet1.xml')
      expect(await xml(a.client)).toBe(await xml(b.client))
      await a.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      const back = await state(a.client)
      expect(await state(b.client)).toEqual(back)
      // (what a sort of another moved since is not taken back, as a text typed there is not)
      if (want && !name.includes('sort')) expect(Object.values(back)).not.toContain(want)
      await b.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      expect(await state(b.client)).toEqual(await state(a.client))
      if (want && !name.includes('typed over') && !name.includes('sort')) expect(await state(a.client)).toEqual(before)
    }, 30_000)
