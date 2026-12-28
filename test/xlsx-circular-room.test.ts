/**
 * Random rooms: circles the file holds, errors, an array formula, spills, functions computed at every change, rows and
 * sheets inserted, moved and deleted, sorts, two copies whose edits cross (one of them offline at times) and one that
 * joins later. After each step every copy shows the same. The seeds are ones whose copies ended apart while who is in
 * a circle followed from how far a read got.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { compact } from '../src/collab/compact'
import { decode, encode } from '../src/collab/codec'
import { at, book } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const COLS = 3
const ROWS = 4
const TOTAL = COLS * ROWS
const name = (i: number) => String.fromCharCode(65 + (i % COLS)) + (1 + Math.floor(i / COLS))
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

async function play(seed: number) {
  let n = seed * 101 + 7
  const rnd = () => (n = (n * 48271) % 2147483647) / 2147483647
  const ri = (k: number) => Math.floor(rnd() * k)
  const cell = () => name(ri(TOTAL))
  const kinds = [
    () => `${cell()}*0.3+${1 + ri(9)}`,
    () => `IF(${cell()}>6,${cell()}*0.1,${cell()}*0.2)+${1 + ri(9)}`,
    () => `SUM(${name(ri(3))}:${name(9 + ri(3))})*0.05+1`,
    () => `nm*0.3+1`,
    () => `SUM(S2:S3!A1)*0.3+${cell()}*0.2`,
    () => `IFERROR(${cell()}/${cell()},${cell()}*0.2)`,
    () => `IF(ISERROR(${cell()}),1,2)+${cell()}*0.1`,
    () => `LEN(${cell()}&"x")+0`,
    () => `${cell()}+NA()`,
    () => `INDIRECT("${cell()}")*0.2+1`,
    () => `SUM(OFFSET(A1,${ri(ROWS - 1)},${ri(COLS)},2,1))*0.2`,
    () => `SUM(E1:E3)*0.1`,
    () => `SUM(${name(0)}:${name(TOTAL - 1)})*0.01`,
  ]
  const formula = () => kinds[ri(kinds.length)]()

  // the file: numbers, and formulas holding values of their own (circles among them), with an array formula in E
  let xml = ''
  for (let r = 0; r < ROWS; r++) {
    let row = ''
    for (let c = 0; c < COLS; c++) row += rnd() < 0.4 ? `<c r="${name(r * COLS + c)}"><f>${esc(formula())}</f><v>${50 + ri(40)}</v></c>` : `<c r="${name(r * COLS + c)}"><v>${ri(9)}</v></c>`
    if (r === 0) row += `<c r="E1"><f t="array" ref="E1:E3">${cell()}+{1;2;3}</f><v>1</v></c>`
    if (r > 0 && r < 3) row += `<c r="E${r + 1}"><v>2</v></c>`
    if (!r) row += `<c r="H1"><v>0</v></c>`
    xml += `<row r="${r + 1}">${row}</row>`
  }
  const other = '<row r="1"><c r="A1"><v>3</v></c></row>'
  const src = await book({ names: '<definedName name="nm">S!$B$2</definedName>', sheets: [{ name: 'S', rows: xml }, { name: 'S2', rows: other }, { name: 'S3', rows: other }] })

  const hub = new CollabHub()
  const copies: { client: DocumentClient; collab: Collab; transport: MemoryTransport }[] = []
  const join = async (who: string) => {
    const client = await DocumentClient.open(src, { worker: false })
    const transport = new MemoryTransport(hub, () => 1)
    const collab = startCollab(client, { transport, room: 'r', user: { name: who } })
    for (let i = 0; i < 400 && collab.status !== 'live'; i++) await sleep(5)
    copies.push({ client, collab, transport })
  }
  const settle = async () => {
    for (let i = 0; i < 600; i++) {
      await sleep(5)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error(`seed ${seed}: did not settle`)
  }
  /** every value each sheet of a copy shows */
  const shown = async (client: DocumentClient) => {
    const out: string[] = []
    const sheets = (client as unknown as { engine: { xed(): { workbook: { sheets: unknown[] } } } }).engine.xed().workbook.sheets.length
    for (let sheet = 0; sheet < sheets; sheet++) {
      await client.call('xlsx.load', sheet)
      const block: any = await client.call('xlsx.block', sheet, 0, 8)
      for (const row of block.rows) for (const x of row.cells) if (x[1] !== '') out.push(`${sheet}!${String.fromCharCode(65 + x[0])}${row.r + 1}=${x[1]}`)
    }
    return out.join(' ')
  }
  const edit = async (client: DocumentClient) => {
    const k = ri(20)
    const r = ri(ROWS)
    const c = ri(COLS)
    let op: [string, ...unknown[]]
    if (k < 2) op = ['xlsx.undo']
    else if (k === 2) op = ['xlsx.redo']
    else if (k === 3) op = ['xlsx.sheetOp', 0, { op: rnd() < 0.5 ? 'insertRows' : 'deleteRows', at: 1 + ri(ROWS), n: 1 }]
    else if (k === 4) op = ['xlsx.bookOp', rnd() < 0.5 ? { op: 'move', from: ri(3), to: ri(3) } : rnd() < 0.5 ? { op: 'add', name: 'N' + ri(99), after: ri(3) } : { op: 'rename', index: ri(3), name: 'R' + ri(99) }]
    else if (k === 5 && rnd() < 0.4) op = ['xlsx.bookOp', rnd() < 0.5 ? { op: 'delete', index: 2 } : { op: 'duplicate', index: ri(2) }]
    else if (k === 6) op = ['xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: c, r1: ROWS - 1, c1: c }, col: c, desc: rnd() < 0.5 }]
    else if (k === 7) op = ['xlsx.sheetOp', 0, { op: 'clear', range: { r0: r, c0: c, r1: Math.min(ROWS - 1, r + 1), c1: c } }]
    else if (k === 8) op = ['xlsx.set', 0, [{ ...at('G1'), input: rnd() < 0.3 ? '' : `=${cell()}:${cell()}*2` }]]
    else if (k < 11) op = ['xlsx.set', 0, [{ ...at('H1'), input: String(ri(12)) }]]
    else op = ['xlsx.set', 0, [{ ...at(cell()), input: rnd() < 0.65 ? '=' + formula() : String(ri(12)) }]]
    // (an edit may be refused: a sort of a range an array is in, a sheet that is gone)
    await (client.call as (...a: unknown[]) => Promise<unknown>)(...op).catch(() => {})
  }

  try {
    await join('a')
    await join('b')
    const [a, b] = copies
    for (let i = 0; i < 2; i++) {
      await edit(a.client)
      await settle()
    }
    let joined = false
    for (let step = 0; step < 6; step++) {
      const offline = rnd() < 0.15
      if (offline) b.transport.drop()
      let back = false
      // (an edit that must be ordered before it is made waits for the connection: it comes back by itself then)
      const timer = offline ? setTimeout(() => ((back = true), b.transport.connect()), 400) : undefined
      await Promise.all([edit(a.client), edit(b.client), ...(rnd() < 0.3 ? [edit(a.client)] : [])])
      if (offline) {
        clearTimeout(timer)
        await sleep(40)
        if (!back) b.transport.connect()
      }
      if (!joined && rnd() < 0.2) {
        await settle()
        await join('late')
        await settle()
        await sleep(100)
        joined = true
      }
      await settle()
      const all: string[] = []
      for (const c of copies) all.push(await shown(c.client))
      for (const x of all) expect([seed, step, x]).toEqual([seed, step, all[0]])
    }
  } finally {
    // (the sessions finish what they are saying to the hub before their documents close)
    copies.forEach((c) => c.collab.close())
    await sleep(20)
    copies.forEach((c) => c.client.destroy())
  }
}

describe('#416 circles in a room', () => {
  test('random edits of two copies and a joiner: the same values everywhere', async () => {
    for (const seed of [104, 222, 453, 485, 993, 1458, 2071, 2124, 2853, 2970, 3026]) await play(seed)
  }, 120_000)
})

/** (on a copy that joins from a snapshot the cells such a formula filled once are not known: it must not matter) */
const OWN_SPILLS = [
  '=SEQUENCE(MAX(1,MIN(3,A3)))',
  '=SEQUENCE(T!A1)+A3',
  '=SEQUENCE(T!A1)+SUM(A:A)*0',
  '=SEQUENCE(1,T!A1)+SUM(1:1)*0',
]

describe('a dynamic array formula that asks for a cell of its own spill', () => {
  for (const iterate of [false, true]) {
    test(`shows 0 and fills nothing, in every copy${iterate ? ', iterative calculation on' : ''}`, async () => {
      for (const input of OWN_SPILLS) {
        const src = await book({ calcPr: iterate ? '<calcPr iterate="1"/>' : undefined, sheets: [{ name: 'S', rows: '' }, { name: 'T', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }] })
        const hub = new CollabHub()
        const copies: { client: DocumentClient; collab: Collab }[] = []
        const join = async (file: Parameters<typeof DocumentClient.open>[0], base?: number) => {
          const client = await DocumentClient.open(file, { worker: false })
          await client.call('xlsx.load', 0)
          await client.call('xlsx.load', 1)
          const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'u' }, base })
          for (let i = 0; i < 400 && collab.status !== 'live'; i++) await sleep(1)
          copies.push({ client, collab })
        }
        const settle = async () => {
          for (let i = 0; i < 600; i++) {
            await sleep(1)
            await Promise.all(copies.map((c) => c.collab.session.idle()))
            if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
          }
          throw new Error('did not settle')
        }
        const set = async (who: number, sheet: number, c: number, text: string) => {
          await copies[who].client.call('xlsx.set', sheet, [{ r: 0, c, input: text }])
          await settle()
        }
        /** column A and row 1 of the first sheet of every copy */
        const shown = () => Promise.all(copies.map(async ({ client }) => {
          const out: unknown[] = []
          for (const [r, c] of [[0, 0], [1, 0], [2, 0], [0, 1], [0, 2]]) out.push((await client.call('xlsx.cell', 0, r, c))?.value ?? '')
          return out.join()
        }))
        await join(src)
        await set(0, 0, 0, input)
        // (one that spills over what it asks for only once the input is larger)
        await set(0, 1, 0, '3')
        const server = await DocumentClient.open(src, { worker: false })
        await server.call('xlsx.load', 0)
        const snap = decode(encode(await compact(server, { batches: hub.rooms.get('r')!.log }))) as Parameters<CollabHub['snapshot']>[1]
        const held = await server.call('save')
        server.destroy()
        expect(hub.snapshot('r', snap)).toBe(true)
        await join(held, snap.seq)
        for (const [who, value] of [[0, '3'], [1, '1'], [1, '2'], [0, '3']] as const) {
          await set(who, 1, 0, value)
          const v = await shown()
          expect([input, v[1]]).toEqual([input, v[0]])
          if (value === '3') expect([input, v[0]]).toEqual([input, '0,,,,'])
        }
        for (const { client, collab } of copies) {
          collab.close()
          client.destroy()
        }
      }
    })
  }
})
