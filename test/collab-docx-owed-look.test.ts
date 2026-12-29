/**
 * A paragraph that comes from someone else is shown first as they had it, then as its style says (the engine works it out).
 * A change of one's own that waits for the server is taken back and made again around what arrives: what is put back then
 * can be the paragraph as it was at first (#960).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { at, closeAll, load, room, settle, type Copy } from './docx-copies'

afterEach(closeAll)

const paste = (c: Copy, pa: string, o: number, html: string) =>
  c.ed.pasteRich(at(pa, o), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
const withTable = (who: string) => `<p>${who} one</p><table><tr><td>t</td></tr></table><p>${who} two</p>`

/** the paragraphs: style, space before, outline level, whether bold, text */
const shown = (c: { st: Copy['st'] }) =>
  c.st.blocks.map((b) => (b.t === 'p' ? `${b.sid ?? ''} ${b.ps.before ?? 0} ${b.ps.outline ?? '-'} ${b.runs.some((r) => r.t === 'text' && r.s.b) ? 'bold' : ''} ${runsText((b as Paragraph).runs as RRun[])}` : '[table]'))

/** Ben's paste is on its way while Ann makes `acts`, one after the other */
async function during(body: string, setUp: (a: Copy) => unknown, ben: (b: Copy) => void, ...acts: ((a: Copy) => void)[]) {
  const { copies: [a, b], late } = await room(await bareDocx(body))
  await setUp(a)
  await settle(a, b)
  b.wire.ms = 150
  ben(b)
  await Bun.sleep(5)
  b.wire.ms = 1
  for (const act of acts) {
    act(a)
    // (long enough for Ben to have it, and for his engine to have worked it out)
    await Bun.sleep(30)
  }
  await Bun.sleep(100)
  await settle(a, b)
  const cat = await late()
  await settle(a, b, cat)
  const want = shown(await load((await a.client.call('save')) as Blob))
  for (const c of [a, b, cat]) expect(shown(c)).toEqual(want)
  return want
}
const heading = (kind: 'h1' | 'h2') => (a: Copy) => {
  a.ed.input.lastSel = at('1', 1)
  return a.ed.applyCanon(kind)
}
const enter = (a: Copy) => opEnter(a.ed, at('1', 4))

describe('a paragraph of someone else looks as its style says in every copy', () => {
  for (const kind of ['h1', 'h2'] as const)
    test(`the line after a heading (${kind}), when both paste a table in that heading`, async () => {
      const got = await during(para('One') + para('Head') + para('End'), heading(kind), (b) => paste(b, '1', 2, withTable('Ben')), enter, (a) => paste(a, '1', 2, withTable('Ann')))
      expect(got).toHaveLength(8)
      // the empty line is no heading: no space above, not in the outline
      expect(got[6]).toBe('Normal 0 -  ')
    }, 20_000)
  test('the same before a table, where the empty line is the last one', async () => {
    const got = await during(para('One') + para('Head') + table([['x']]) + para('End'), heading('h1'), (b) => paste(b, '1', 2, withTable('Ben')), enter, (a) => paste(a, '1', 2, withTable('Ann')))
    expect(got[6]).toBe('Normal 0 -  ')
  }, 20_000)
  test('a style given to that line afterwards', async () => {
    const got = await during(para('One') + para('Head') + para('End'), heading('h1'), (b) => paste(b, '1', 2, withTable('Ben')), enter, (a) => {
      a.ed.input.lastSel = at('2', 0)
      void a.ed.applyCanon('h2')
    }, (a) => paste(a, '1', 2, withTable('Ann')))
    expect(got[6]).toMatch(/^Heading2 \d+ 1 /)
  }, 20_000)
})

/**
 * Two or three people in a document of headings, texts and tables at once: Enter at the end and in the middle, styles,
 * pasted tables, joined paragraphs, Undo. Each is as slow as it comes, so that there is something of one's own on the way
 * when others' arrives. More by hand: `OWED_FROM=1000 OWED_SEEDS=2000`.
 */
const SEEDS = +(process.env.OWED_SEEDS ?? 12)
async function random(seed: number) {
  let n = seed * 7919 + 13
  const rnd = () => ((n = (Math.imul(n ^ (n >>> 15), 2246822519) + 0x6d2b79f5) | 0), ((n ^ (n >>> 13)) >>> 0) / 2 ** 32)
  const pick = <T>(xs: readonly T[]) => xs[Math.floor(rnd() * xs.length)]
  const { copies } = await room(await bareDocx(para('One') + para('Head') + para('Next') + table([['x']]) + para('End')), ['a', 'b', ...(rnd() < 0.3 ? ['c'] : [])])
  const log: string[] = []
  let k = 0
  try {
    const [first] = copies
    for (const pa of ['1', '2']) {
      first.ed.input.lastSel = at(pa, 1)
      await first.ed.applyCanon(pick(['h1', 'h2', 'title']))
    }
    await settle(...copies)
    for (let round = 0; round < 3; round++) {
      // (one is slow, and what the others do in that time is about the same few paragraphs)
      const slow = Math.floor(rnd() * copies.length)
      await Promise.all(copies.map(async (c, who) => {
        c.wire.ms = who === slow ? 150 : 1
        const acts = Array.from({ length: who === slow ? 1 : 2 + Math.floor(rnd() * 3) }, () => [pick(who === slow ? ['paste', 'paste', 'paste', 'join', 'enter'] : ['enter', 'enter', 'paste', 'paste', 'style', 'join', 'type', 'undo']), rnd(), rnd(), pick([5, 30, 30])] as const)
        for (const [act, where, at0, wait] of acts) {
          const paras = c.st.blocks.flatMap((b, i) => (b.t === 'p' ? [[String(i), plen(b.runs as RRun[])] as const] : []))
          const [pa, end] = paras[1 + Math.floor(where * where * Math.min(3, paras.length - 1))]
          // (Enter mostly at the end, where the line after a heading is made; a paste mostly inside)
          const o = act === 'enter' ? (at0 < 0.8 ? end : Math.floor(end / 2)) : act === 'paste' ? Math.floor(at0 * end) : end
          log.push(`${who} ${act} ${pa}:${o}`)
          if (act === 'enter') opEnter(c.ed, at(pa, o))
          else if (act === 'paste') paste(c, pa, o, withTable(`w${++k}`))
          else if (act === 'style') {
            c.ed.input.lastSel = at(pa, 0)
            await c.ed.applyCanon(at0 < 0.5 ? 'h1' : 'normal')
          } else if (act === 'join') opBackspace(c.ed, at(pa, 0))
          else if (act === 'type') opInsert(c.ed, at(pa, o), `t${++k}`)
          else c.ed.undo()
          await Bun.sleep(wait)
          // (sent; what comes after is fast)
          if (who === slow) c.wire.ms = 1
        }
      }))
      for (const c of copies) c.wire.ms = 1
      await settle(...copies)
      const want = shown(await load((await first.client.call('save')) as Blob))
      for (const c of copies) expect(shown(c)).toEqual(want)
    }
  } catch (e) {
    throw new Error(`seed ${seed}: ${(e as Error).message.slice(0, 900)}\n${log.join('\n')}`)
  } finally {
    closeAll()
  }
}

test('many people at random: every copy shows each paragraph as the file read again does', async () => {
  const bad: string[] = []
  for (let i = 0, seed = +(process.env.OWED_FROM ?? 12); i < SEEDS; i++, seed++) await random(seed).catch((e: Error) => bad.push(e.message))
  if (bad.length) throw new Error(`${bad.length} of ${SEEDS}:\n${bad.slice(0, 3).join('\n\n')}\n${bad.map((b) => b.split(':')[0]).join(', ')}`)
}, 900_000)
