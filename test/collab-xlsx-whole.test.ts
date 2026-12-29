/** whole columns in a room: named as such, they reach every row every copy has (#652) */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { COPY_PAGED } from '../src/core/xlsx/types'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const WHOLE = 1_048_575
const csv = new Blob(['id,amount\n' + Array.from({ length: 3000 }, (_, i) => `${i},1`).join('\n') + '\n'])

async function open(hub: CollabHub, name: string, params: { residentCells?: number; pageRows?: number } = {}, src = csv) {
  const client = await DocumentClient.open(src, { worker: false, name: 'a.csv', ...params })
  const transport = new MemoryTransport(hub, () => 1)
  return { client, transport, collab: startCollab(client, { transport, room: 'x', user: { name } }) }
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

const column = async (client: DocumentClient, c: number) => {
  await client.call('xlsx.load', 0)
  return client.call('xlsx.stats', 0, { r0: 0, c0: c, r1: WHOLE, c1: c })
}

test('a whole column cleared while the sheet of another copy is not read yet is cleared to its end there', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  // (Ann clears before her rows are all in, too: the edit waits for them)
  await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 1, r1: WHOLE, c1: 1 } })
  await settle([a.collab, b.collab])
  expect((await column(a.client, 1))!.count).toBe(0)
  expect((await column(b.client, 1))!.count).toBe(0)
  expect((await column(b.client, 0))!.count).toBe(3001)
})

test('a row inserted meanwhile does not end a whole column: what is at its end is cleared too', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  for (const x of [a, b]) await x.client.call('xlsx.load', 0)
  b.transport.drop()
  await b.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 1, r1: WHOLE, c1: 1 } })
  await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
  await a.client.call('xlsx.set', 0, [{ r: 0, c: 1, input: 'new' }])
  await a.client.call('xlsx.set', 0, [{ r: 3001, c: 1, input: 'last' }])
  b.transport.connect()
  await settle([a.collab, b.collab])
  const [x, y] = [await column(a.client, 1), await column(b.client, 1)]
  expect(y).toEqual(x)
  expect(x!.count).toBe(0)
})

test('a CSV sheet is duplicated alike in every copy, one that has not read it too (#739)', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  const res = await a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
  expect(res?.sheets?.map((s) => s.name)).toEqual(['a', 'a (2)'])
  await settle([a.collab, b.collab])
  for (const x of [a, b]) {
    await x.client.call('xlsx.load', 1)
    expect((await x.client.call('xlsx.stats', 1, { r0: 0, c0: 0, r1: WHOLE, c1: 1 }))!.count).toBe(6002)
  }
})

test('what cannot be duplicated is said to who asked in a room too', async () => {
  const hub = new CollabHub()
  const long = new Blob(['id,amount\n' + '1,1\n'.repeat(40_000)])
  const a = await open(hub, 'Ann', { residentCells: 1000, pageRows: 1024 }, long)
  await settle([a.collab])
  await a.client.call('xlsx.load', 0)
  await expect(a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })).rejects.toThrow(COPY_PAGED)
})
