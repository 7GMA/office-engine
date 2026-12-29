/** A session closed and started again on the document that is still open (#513) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const REFUSED = /changed while it was not connected/

const open: { client: DocumentClient; collab: Collab }[] = []
afterEach(() => {
  for (const x of open.splice(0)) {
    x.collab.close()
    x.client.destroy()
  }
})

async function person(hub: CollabHub, src: Blob, name: string) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  let ed: DocxEditor | undefined
  if (client.kind === 'docx') {
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    await client.call('docx.start')
    ed = new DocxEditor(client, st, () => {})
    registerHost(client, 'docx', { editor: ed, st })
  }
  const wire = { ms: 1 }
  const start = (room = 'r', user = name) => startCollab(client, { transport: new MemoryTransport(hub, () => wire.ms), room, user: { name: user } })
  const x = { client, st, ed: ed!, wire, start, collab: start() }
  open.push(x)
  return x
}
type Person = Awaited<ReturnType<typeof person>>

async function settle(...ps: Person[]) {
  let quiet = 0
  for (let i = 0; i < 800; i++) {
    await sleep(2)
    await Promise.all(ps.map((p) => p.collab.session.idle()))
    quiet = ps.every((p) => p.collab.status === 'live' && p.collab.pending === 0 && !p.ed?.busy) && new Set(ps.map((p) => p.collab.session.rev)).size === 1 ? quiet + 1 : 0
    if (quiet > 1) return
  }
  throw new Error(`did not settle: ${ps.map((p) => `${p.collab.status} ${p.collab.session.error ?? ''}`)}`)
}
/** the status once the session has begun or was refused */
async function outcome(p: Person) {
  for (let i = 0; i < 400 && p.collab.status !== 'live' && p.collab.status !== 'error'; i++) await sleep(2)
  return p.collab.status === 'error' ? p.collab.session.error : p.collab.status
}

const text = (p: Person) => p.st.blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t)).join('|')
const at = (o: number): Sel => ({ a: { pa: '0', o }, f: { pa: '0', o } })
const digest = (p: Person) => p.client.direct('collab.digest')

/** both have `aXbcY` */
async function pair() {
  const hub = new CollabHub()
  const src = await bareDocx(para('abc'))
  const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
  await settle(a, b)
  opInsert(a.ed, at(1), 'X')
  await settle(a, b)
  opInsert(b.ed, at(4), 'Y')
  await settle(a, b)
  expect([text(a), text(b)]).toEqual(['aXbcY', 'aXbcY'])
  return { hub, src, a, b }
}

describe('a session closed and started again on the same open document (#513)', () => {
  test('nothing was changed in between: it goes on', async () => {
    const { a, b } = await pair()
    a.collab.close()
    opInsert(b.ed, at(5), 'Z')
    await sleep(20)
    a.collab = a.start()
    await settle(a, b)
    opInsert(a.ed, at(0), 'W')
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['WaXbcYZ', 'WaXbcYZ'])
    expect(await digest(a)).toBe(await digest(b))
  })

  for (const [name, change] of [
    ['undo', (a: Person) => a.ed.undo()],
    ['typing', (a: Person) => opInsert(a.ed, at(0), 'Q')],
    ['a comment', (a: Person) => void a.client.call('comments.set', '000000A1', { id: '000000A1', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'n' })],
    ['the page', (a: Person) => void a.client.call('docx.page', { margins: { left: 40 } } as never)],
  ] as const)
    test(`${name} in between: joining is refused, and says so`, async () => {
      const { a, b } = await pair()
      a.collab.close()
      await sleep(5)
      change(a)
      const mine = text(a)
      a.collab = a.start()
      expect(await outcome(a)).toMatch(REFUSED)
      // (and so is the next try)
      a.collab.close()
      a.collab = a.start()
      expect(await outcome(a)).toMatch(REFUSED)
      opInsert(b.ed, at(0), 'Z')
      await settle(b)
      expect([text(a), text(b)]).toEqual([mine, 'ZaXbcY'])
    })

  test('typed just before it is closed: that is sent, and is no change made in between', async () => {
    const { a, b } = await pair()
    opInsert(a.ed, at(0), 'Q')
    a.collab.close()
    await sleep(30)
    a.collab = a.start()
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['QaXbcY', 'QaXbcY'])
  })

  test('a batch of somebody else is still being applied when it is closed: no change of one`s own', async () => {
    const { a, b } = await pair()
    b.wire.ms = 0
    opInsert(b.ed, at(0), 'Z')
    for (let i = 0; i < 6; i++) {
      await sleep(i % 2)
      a.collab.close()
      a.collab = a.start()
    }
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['ZaXbcY', 'ZaXbcY'])
  })

  test('typed at once after it is started again, before it goes on: that is sent', async () => {
    const { a, b } = await pair()
    a.collab.close()
    a.collab = a.start()
    opInsert(a.ed, at(0), 'Q')
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['QaXbcY', 'QaXbcY'])
  })

  test('closed and started twice and three times without waiting', async () => {
    for (const times of [2, 3]) {
      const { a, b } = await pair()
      for (let i = 0; i < times; i++) {
        a.collab.close()
        a.collab = a.start()
      }
      await settle(a, b)
      expect([text(a), text(b)]).toEqual(['aXbcY', 'aXbcY'])
      opInsert(a.ed, at(1), 'Q')
      await settle(a, b)
      expect([text(a), text(b)]).toEqual(['aQXbcY', 'aQXbcY'])
      expect(await digest(a)).toBe(await digest(b))
    }
  })

  test('with a letter on its way: it is sent once', async () => {
    const { a, b } = await pair()
    a.wire.ms = 20
    opInsert(a.ed, at(0), 'Q')
    for (let i = 0; i < 2; i++) {
      a.collab.close()
      a.collab = a.start()
    }
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['QaXbcY', 'QaXbcY'])
  })

  test('the last of them names another room: refused', async () => {
    const { a } = await pair()
    a.collab.close()
    a.collab = a.start()
    a.collab.close()
    a.collab = a.start('other')
    expect(await outcome(a)).toMatch(/another shared document/)
    expect(text(a)).toBe('aXbcY')
  })

  test('typed between two of them: refused', async () => {
    const { a } = await pair()
    a.collab.close()
    a.collab = a.start()
    opInsert(a.ed, at(0), 'Q')
    a.collab.close()
    a.collab = a.start()
    expect(await outcome(a)).toMatch(REFUSED)
  })

  for (const [file, change] of [
    ['sample.xlsx', (c: DocumentClient) => c.call('xlsx.set', 0, [{ r: 3, c: 3, input: 'mine' }])],
    ['sample.pptx', (c: DocumentClient) => c.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 10, y: 10, w: 50, h: 50 } }])],
  ] as const)
    test(`${file}: goes on when nothing was changed, refused when something was`, async () => {
      const hub = new CollabHub()
      const src = new File([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()], file)
      const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
      await settle(a, b)
      await change(b.client)
      await settle(a, b)
      a.collab.close()
      a.collab = a.start()
      a.collab.close()
      a.collab = a.start()
      await settle(a, b)
      await change(a.client)
      await settle(a, b)
      expect(await digest(a)).toBe(await digest(b))
      a.collab.close()
      await sleep(5)
      await change(a.client)
      a.collab = a.start()
      expect(await outcome(a)).toMatch(REFUSED)
    })
})
