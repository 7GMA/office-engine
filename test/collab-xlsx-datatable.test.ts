/** #724: the results of a what-if data table in a shared room: the same in every copy, and right, whoever changed what first */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const loan = () =>
  book({
    sheets: [
      {
        name: 'Loan',
        rows:
          '<row r="1"><c r="B1"><v>0.1</v></c></row><row r="2"><c r="B2"><v>1000</v></c></row><row r="3"><c r="B3"><f>B1*B2</f><v>100</v></c></row>' +
          '<row r="6"><c r="B6"><f>B3</f><v>100</v></c></row>' +
          '<row r="7"><c r="A7"><v>0.12</v></c><c r="B7"><f t="dataTable" ref="B7:B9" dt2D="0" dtr="0" r1="B1"/><v>120</v></c></row>' +
          '<row r="8"><c r="A8"><v>0.08</v></c><c r="B8"><v>80</v></c></row><row r="9"><c r="A9"><v>0.1</v></c><c r="B9"><v>100</v></c></row>',
      },
    ],
  })

async function open(hub: CollabHub, name: string) {
  const client = await DocumentClient.open(await loan(), { worker: false, name: 'a.xlsx' })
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
const results = async (client: DocumentClient, from = 6) => {
  await client.call('xlsx.load', 0)
  const block = await client.call('xlsx.block', 0, from, from + 3)
  return block!.rows.map((row) => row.cells.find((c) => c[0] === 1)?.[1])
}
const type = (client: DocumentClient, r: number, c: number, input: string) => client.call('xlsx.set', 0, [{ r, c, input }])

for (const first of [0, 1]) {
  test(`the loan and a rate changed at once, ${first ? 'the second' : 'the first'} heard of first; one of them undone; one who joins later`, async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann')
    const b = await open(hub, 'Bo')
    await settle([a.collab, b.collab])
    const order = first ? [b, a] : [a, b]
    const edits = [() => type(a.client, 1, 1, '2000'), () => type(b.client, 7, 0, '0.5')]
    for (const x of order) x.transport.drop()
    await Promise.all(edits.map((e) => e()))
    expect(await results(a.client)).toEqual(['240', '160', '200'])
    expect(await results(b.client)).toEqual(['120', '500', '100'])
    for (const x of order) {
      x.transport.connect()
      await sleep(30)
    }
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(await results(x.client)).toEqual(['240', '1000', '200'])
    // Ann takes back her edit, not the one that came between
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(await results(x.client)).toEqual(['120', '500', '100'])
    const c = await open(hub, 'Cy')
    await settle([a.collab, b.collab, c.collab])
    expect(await results(c.client)).toEqual(['120', '500', '100'])
    // rows inserted by one while the other changes the loan
    b.transport.drop()
    await type(b.client, 1, 1, '3000')
    await c.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 4, n: 1 })
    b.transport.connect()
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) expect(await results(x.client, 7)).toEqual(['360', '1500', '300'])
  }, 20_000)
}
