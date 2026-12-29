/**
 * Sessions closed and started again at any moment (#513): whoever is Live has the document of the room, and nobody is
 * refused who has the document they had. `FROM=1000 SEEDS=500 KIND=xlsx bun test test/collab-join-again-random.test.ts` for more.
 */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

const FROM = Number(process.env.FROM ?? 1)
const SEEDS = Number(process.env.SEEDS ?? 40)
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const sample = async (file: string) => new File([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()], file)

async function person(hub: CollabHub, src: Blob, name: string, ms: number) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  let ed: DocxEditor | undefined
  if (client.kind === 'docx') {
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    await client.call('docx.start')
    ed = new DocxEditor(client, st, () => {})
    registerHost(client, 'docx', { editor: ed, st })
  }
  const start = (user = name) => startCollab(client, { transport: new MemoryTransport(hub, () => ms), room: 'r', user: { name: user }, keepUnsent: false, digestDelay: 5 })
  return { client, st, ed, start, collab: start() as Collab }
}
type Person = Awaited<ReturnType<typeof person>>
type Rnd = (n: number) => number
const rng = (seed: number): Rnd => {
  let x = Math.imul(seed, 0x9e3779b1) | 1
  return (n) => {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    return (x >>> 0) % n
  }
}

/** something done to the document of `p`, or that does nothing to it */
function act(p: Person, r: Rnd, tag: string): Promise<unknown> | void {
  const c = p.client
  if (p.ed) {
    const paras = p.st.blocks.flatMap((b, i) => (b.t === 'p' ? [{ pa: String(i), n: plen(b.runs as RRun[]) }] : []))
    const q = paras[r(paras.length)]
    const at = { pa: q.pa, o: r(q.n + 1) }
    switch (r(8)) {
      case 0: case 1: return opInsert(p.ed, { a: at, f: at }, tag)
      case 2: return opEnter(p.ed, { a: at, f: at })
      case 3: return opDelete(p.ed, { a: { pa: q.pa, o: 0 }, f: at })
      case 4: return void p.ed.undo()
      case 5: return void p.ed.redo()
      case 6: return c.call('docx.page', { ml: 40 + r(3) })
      // (there, and taken back by hand)
      default:
        opInsert(p.ed, { a: at, f: at }, tag)
        return void opDelete(p.ed, { a: at, f: { pa: at.pa, o: at.o + tag.length } })
    }
  }
  if (c.kind === 'xlsx')
    switch (r(8)) {
      case 0: case 1: return c.call('xlsx.set', 0, [{ r: r(3), c: r(3), input: r(3) ? tag : 'same' }])
      case 2: return c.call('xlsx.undo')
      case 3: return c.call('xlsx.redo')
      case 4: return c.call('xlsx.replace', 0, 'nowhere to be found', 'x')
      case 5: return c.call('xlsx.set', 99, [{ r: 0, c: 0, input: 'x' }])
      case 6: return c.call('xlsx.format', 0, { r0: 1, c0: 1, r1: 1, c1: 1 }, { b: r(2) > 0 })
      default: return c.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 })
    }
  switch (r(7)) {
    case 0: case 1: return c.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: r(300), y: 10, w: 50, h: 50 } }])
    case 2: case 3: return c.call('pptx.undo', r(3) === 0)
    case 4: return c.call('pptx.stamp')
    case 5: return c.call('pptx.forget')
    default: return c.call('pptx.slides', { op: 'hide', index: 0, hidden: r(2) > 0 })
  }
}

async function until(what: () => boolean, say: () => string) {
  for (let i = 0; !what(); i++) {
    if (i > 2000) throw new Error(say())
    await sleep(2)
  }
}

for (const file of ['a.docx', 'sample.xlsx', 'sample.pptx'].filter((f) => f.includes(process.env.KIND ?? '')))
  test(`${file}: closed and started again at any moment`, async () => {
    const src = file === 'a.docx' ? await bareDocx(para('one') + para('two') + table([['a', 'b']]) + para('three')) : await sample(file)
    let [live, refused, back] = [0, 0, 0]
    for (let seed = FROM; seed < FROM + SEEDS; seed++) {
      const r = rng(seed)
      const hub = new CollabHub()
      const a = await person(hub, src, 'Ann', r(4))
      const b = await person(hub, src, 'Bob', r(4))
      const run = (p: Person, tag: string) => void Promise.resolve(act(p, r, tag)).catch(() => {})
      const mark = async () => `${await a.client.direct('collab.digest')} ${JSON.stringify(a.st.blocks.map((x) => (x.t === 'p' ? x.pid : x.t === 'tbl' ? x.tid : '')))}`
      const at = (what: string) => `${file}, seed ${seed}: ${what}; ${a.collab.status} ${a.collab.session.error ?? ''}, ${b.collab.status} ${b.collab.session.error ?? ''}`
      try {
        const quiet = (ps: Person[]) => () => ps.every((p) => !p.collab.session.working && p.collab.status === 'live' && !p.collab.pending && !p.ed?.busy) && new Set(ps.map((p) => p.collab.session.rev)).size === 1
        await until(quiet([a, b]), () => at('did not begin'))
        for (let round = 0; round < 3; round++) {
          for (let i = r(4); i > 0; i--) {
            run(r(2) ? a : b, `${i}x`)
            if (r(2)) await sleep(r(5))
          }
          const calm = r(2) > 0
          if (calm) await until(quiet([a, b]), () => at('did not settle before'))
          a.collab.close()
          const before = calm ? await mark() : ''
          for (let i = r(4); i > 0; i--) {
            run(a, `${i}y`)
            if (r(3) === 0) run(b, `${i}z`)
            if (r(2)) await sleep(r(5))
            if (r(6) === 0) a.collab.close()
          }
          if (calm) await until(() => !a.ed?.busy, () => at('busy'))
          const after = calm ? await mark() : ''
          a.collab = a.start(r(3) ? 'Ann' : 'Anna')
          if (r(4) === 0) {
            a.collab.close()
            a.collab = a.start()
          }
          await until(() => a.collab.status === 'live' || a.collab.status === 'error', () => at('neither joined nor refused'))
          if (a.collab.status === 'error') {
            // (another name with changes not sent: refused for that)
            if (/another user/.test(a.collab.session.error!)) break
            if (!/changed while it was not connected/.test(a.collab.session.error!)) throw new Error(at('stopped'))
            if (calm && before === after) throw new Error(at(`refused without a change: ${before}`))
            refused++
            break
          }
          if (calm && before !== after) throw new Error(at(`joined with a change: ${before} ${after}`))
          if (before && before === after) back++
          live++
          await until(quiet([a, b]), () => at('did not settle after'))
          const [x, y] = await Promise.all([a, b].map((p) => p.client.direct('collab.digest')))
          if (x !== y) throw new Error(at(`live with another document: ${x} ${y}`))
        }
      } finally {
        for (const p of [a, b]) {
          p.collab.close()
          p.client.destroy()
        }
      }
    }
    if (SEEDS > 20) expect([live, refused, back].every((n) => n > SEEDS / 10)).toBe(true)
    if (process.env.SEEDS) console.log(file, { live, refused, back })
  }, 900_000)
