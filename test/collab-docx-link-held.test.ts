/**
 * A link asked for in a document while others write (#413): it goes to the text that was selected, where that is when
 * the address is given; to nothing once that text is gone.
 */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { Rng } from './collab-fuzz-lib'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor: ed, st })
  return { client, st, ed, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
}
type Copy = Awaited<ReturnType<typeof join>>
async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
/** each paragraph, its links in brackets */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? (b.runs as RRun[]).map((r) => { const h = (r as { href?: string }).href; return h ? `[${runsText([r])}](${h})` : runsText([r]) }).join('').replace(/\]\(([^)]*)\)\[(?=[^\]]*\]\(\1\))/g, '') : b.t === 'tbl' ? `|${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join(',')).join(';')}|` : b.t))

const URL = 'https://site.test'
const LINKED = `<w:p><w:hyperlink w:anchor="old"><w:r><w:t>TARGET</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>`
type Case = { body: string; sel: Sel; then: (b: Copy) => unknown; want: string[] | null; url?: string | null }
const cases: Record<string, Case> = {
  'typed in front of it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opInsert(b.ed, at(0, 0), 'new words '), want: [`new words [TARGET](${URL})`] },
  'typed after it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opInsert(b.ed, at(0, 6), ' more'), want: [`[TARGET](${URL}) more`] },
  'typed in it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opInsert(b.ed, at(0, 3), 'xx'), want: [`[TARxxGET](${URL})`] },
  'the selection made backwards': { body: para('a TARGET'), sel: { a: { pa: '0', o: 8 }, f: { pa: '0', o: 2 } }, then: (b) => opInsert(b.ed, at(0, 2), 'new '), want: [`a new [TARGET](${URL})`] },
  'a paragraph put in before': { body: para('one') + para('TARGET'), sel: at(1, 0, 1, 6), then: (b) => opEnter(b.ed, at(0, 1)), want: ['o', 'ne', `[TARGET](${URL})`] },
  'Enter in it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opEnter(b.ed, at(0, 3)), want: [`[TAR](${URL})`, `[GET](${URL})`] },
  'the start of it deleted': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => opDelete(b.ed, at(0, 0, 0, 5)), want: [`[GET](${URL}) z`] },
  'all of it deleted': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => opDelete(b.ed, at(0, 1, 0, 8)), want: null },
  'its paragraph deleted': { body: para('one') + para('TARGET') + para('end'), sel: at(1, 0, 1, 6), then: (b) => opDelete(b.ed, at(0, 3, 1, 6)), want: null },
  'written over': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => { opDelete(b.ed, at(0, 2, 0, 8)); opInsert(b.ed, at(0, 2), 'other') }, want: null },
  'of three paragraphs the first deleted': { body: para('one') + para('two') + para('three') + para('end'), sel: at(0, 0, 2, 5), then: (b) => opDelete(b.ed, at(0, 0, 1, 0)), want: [`[two](${URL})`, `[three](${URL})`, 'end'] },
  'a caret, the address put in there': { body: para('a z'), sel: at(0, 2), then: (b) => opInsert(b.ed, at(0, 0), 'new '), want: [`new a [${URL}](${URL})z`] },
  'a caret in a link, words before it': { body: LINKED, sel: at(0, 3), then: (b) => opInsert(b.ed, at(0, 0), 'new '), want: [`new [TARGET](${URL}) after`] },
  'a caret in a link that is deleted': { body: LINKED, sel: at(0, 3), then: (b) => opDelete(b.ed, at(0, 0, 0, 6)), want: null },
  'a link taken off, words before it': { body: LINKED, sel: at(0, 3), url: null, then: (b) => opInsert(b.ed, at(0, 0), 'new '), want: ['new TARGET after'] },
  'in a table, words in another cell': { body: table([['a', 'TARGET']]) + para('end'), sel: { a: { pa: '0.0.1.0', o: 0 }, f: { pa: '0.0.1.0', o: 6 } }, then: (b) => { opInsert(b.ed, { a: { pa: '0.0.1.0', o: 0 }, f: { pa: '0.0.1.0', o: 0 } }, 'x '); opEnter(b.ed, at(1, 1)) }, want: [`|a,x [TARGET](${URL})|`, 'e', 'nd'] },
}
for (const [name, c] of Object.entries(cases))
  test(`a link asked for, and meanwhile: ${name}`, async () => {
    const hub = new CollabHub()
    const src = await bareDocx(c.body)
    const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bo', src)]
    await settle([a, b])
    const gone: unknown[] = []
    a.ed.onHeldGone = (h) => gone.push(h)
    a.ed.input.lastSel = c.sel
    const held = a.ed.holdLink()!
    await c.then(b)
    await settle([a, b])
    const before = said(a.st.blocks)
    expect(gone.length).toBe(c.want ? 0 : 1)
    await a.ed.setLink(c.url === undefined ? URL : c.url, held.sel, held)
    await settle([a, b])
    expect(said(a.st.blocks)).toEqual(c.want ?? before)
    expect(said(b.st.blocks)).toEqual(said(a.st.blocks))
    expect(a.ed.linkHolds.size).toBe(c.want ? 1 : 0)
  })

test('held text through random edits of another', async () => {
  const seeds = Number(process.env.HELD_SEEDS ?? 60)
  for (let seed = 1; seed <= seeds; seed++) {
    const rng = new Rng(seed * 131 + 9)
    // (each letter once: the text tells where each went)
    let next = 0x4e00
    const fresh = (n: number) => String.fromCharCode(...Array.from({ length: n }, () => next++))
    let lines = Array.from({ length: 1 + rng.int(3) }, () => fresh(2 + rng.int(6)))
    const src = await bareDocx(lines.map((l) => para(l)).join('') + para('end'))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bo', src)]
    await settle([a, b])
    let gone = 0
    a.ed.onHeldGone = () => gone++
    const all = lines.join('\n')
    let [x, y] = [rng.int(all.length), rng.int(all.length)].sort((p, q) => p - q)
    y++
    const text = all.slice(x, y)
    if (!text.replaceAll('\n', '')) continue
    const place = (o: number) => { let pa = 0; while (o > lines[pa].length) o -= lines[pa++].length + 1; return { pa: String(pa), o } }
    const sel = { a: place(x), f: place(y) }
    a.ed.input.lastSel = sel
    const held = a.ed.holdLink()!
    const log: string[] = []
    for (let step = 0; step < 4 && y > x; step++) {
      const s = lines.join('\n')
      const from = rng.int(s.length + 1)
      const to = rng.chance(0.5) ? from : Math.min(s.length, from + rng.int(5))
      const put = to > from ? '' : rng.chance(0.25) ? '\n' : fresh(1 + rng.int(3))
      log.push(`${from}-${to} ${JSON.stringify(put)}`)
      const at = { a: place(from), f: place(to) }
      if (put === '\n') opEnter(b.ed, at)
      else if (put) opInsert(b.ed, at, put)
      else opDelete(b.ed, at)
      if (put) {
        if (from <= x) x += put.length
        if (from < y) y += put.length
      } else {
        x -= Math.max(0, Math.min(to, x) - from)
        y -= Math.max(0, Math.min(to, y) - from)
      }
      lines = (s.slice(0, from) + put + s.slice(to)).split('\n')
      if (!lines.join('\n').slice(x, y).replaceAll('\n', '')) y = x
      await settle([a, b])
    }
    const why = `seed ${seed}: ${JSON.stringify(text)} ${JSON.stringify(lines)} ${log.join('; ')}`
    expect(gone > 0, why).toBe(y <= x)
    if (y > x) {
      await a.ed.setLink(URL, held.sel, held)
      await settle([a, b])
      const linked = said(a.st.blocks).join('').match(/\[[^\]]*\]/g)?.map((t) => t.slice(1, -1)).join('') ?? ''
      expect(linked, why).toBe(lines.join('\n').slice(x, y).replaceAll('\n', ''))
      expect(said(b.st.blocks), why).toEqual(said(a.st.blocks))
    }
    for (const c of [a, b]) (c.collab.close(), c.client.destroy())
  }
}, 60_000)
