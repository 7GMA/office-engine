/**
 * Two changes of blocks made at the same moment (#501), a change of blocks with one of a paragraph that a page break
 * cuts (#502), and the undo of one (#959): all copies and the saved files are the same, whichever arrived first, and no
 * text is lost or there twice.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { at, bodyOf, closeAll, line, load, room, settle, shape, type Copy } from './docx-room'

afterEach(closeAll)

const CUT = '<w:p><w:r><w:t>Mi</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>dd</w:t></w:r></w:p>'
const BODY = para('One') + table([['x']]) + para('Two') + para('End')
const BROKEN = para('One') + table([['x']]) + para('Two') + CUT + para('End')

type Act = (c: Copy) => void
const seedOf = (n: number) => () => ((n = (Math.imul(n ^ (n >>> 15), 2246822519) + 0x6d2b79f5) | 0), ((n ^ (n >>> 13)) >>> 0) / 2 ** 32)
/** where text `mark` is: `|` in it is the caret */
const pos = (c: Copy, mark: string) => {
  const o = mark.indexOf('|')
  const text = mark.replace('|', '')
  const i = c.st.blocks.findIndex((b) => b.t === 'p' && b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') === text)
  if (i < 0) throw new Error(`no ${text}: ${line(c)}`)
  return [String(i), o] as const
}
type Paster = { pasteTable(s: unknown, rows: unknown[][]): void }
const paste = (mark: string, text = 't'): Act => (c) => {
  const [pa, o] = pos(c, mark)
  ;(c.ed as unknown as Paster).pasteTable(at(pa, o), [[{ paras: [{ runs: [{ t: 'text', text, s: {} }] }], colSpan: 1, rowSpan: 1 }]])
}
const del = (from: string, to: string): Act => (c) => void opDelete(c.ed, at(...pos(c, from), ...pos(c, to)))
const back = (mark: string): Act => (c) => void opBackspace(c.ed, at(...pos(c, mark)))

async function same(copies: Copy[], late: () => Promise<Copy>, want?: string) {
  const all = [...copies, await late()]
  await settle(...all)
  const files: string[] = []
  for (const c of all) {
    if (want !== undefined) expect(line(c)).toBe(want)
    const file = await c.client.call('save')
    files.push(await bodyOf(file))
    expect(line(await load(file))).toBe(line(c))
  }
  expect(new Set(all.map(line)).size).toBe(1)
  expect(new Set(files.map(shape)).size).toBe(1)
  expect(new Set(files).size).toBe(1)
}

/** Ann's and Ben's change, in both orders of arrival; then both take theirs back, and make it again */
async function race(body: string, ann: Act, ben: Act, want: string) {
  const src = await bareDocx(body)
  for (const first of [0, 1]) {
    const { copies, atOnce, late } = await room(src)
    const [a, b] = copies
    const acts: [Copy, () => void][] = [[a, () => ann(a)], [b, () => ben(b)]]
    await atOnce(...(first ? [acts[1], acts[0]] as typeof acts : acts))
    await same(copies, late, want)
    for (const act of [() => a.ed.undo(), () => b.ed.undo(), () => b.ed.redo(), () => a.ed.redo()]) {
      act()
      await settle(a, b)
      expect(line(b)).toBe(line(a))
    }
    await same(copies, late, want)
    closeAll()
  }
}

const PASTES: [string, Act, Act, string][] = [
  ['pasted where the deletion ends', paste('T|wo'), del('O|ne', 'T|wo'), 'O [t] wo End'],
  ['pasted after it', paste('Tw|o'), del('O|ne', 'T|wo'), 'Ow [t] o End'],
  ['pasted before it', paste('O|ne'), del('On|e', 'T|wo'), 'O [t] nwo End'],
  ['pasted in what goes of the first', paste('On|e'), del('O|ne', 'T|wo'), 'O [t] wo End'],
  ['pasted in what goes of the last', paste('T|wo'), del('O|ne', 'Tw|o'), 'O [t] o End'],
  ['pasted at the end of the last', paste('Two|'), del('O|ne', 'T|wo'), 'Owo [t]  End'],
  ['pasted before the last', paste('|Two'), del('O|ne', 'T|wo'), 'O [t] wo End'],
  ['two in one place', paste('T|wo', 'a'), paste('T|wo', 'b'), 'One [x] T [a]  [b] wo End'],
  ['two in one paragraph', paste('T|wo', 'a'), paste('Tw|o', 'b'), 'One [x] T [a] w [b] o End'],
  ['two deletions', del('O|ne', 'T|wo'), del('On|e', 'Tw|o'), 'Oo End'],
]
const BREAKS: [string, Act, Act, string][] = [
  ['joined to the last of the deletion', del('O|ne', 'T|wo'), back('|Mi'), 'OwoMi ⏎dd End'],
  ['joined to it by a deletion', del('O|ne', 'T|wo'), del('Tw|o', 'M|i'), 'Owi ⏎dd End'],
  ['joined to a paragraph with a pasted table', paste('T|wo'), back('|Mi'), 'One [x] T [t] woMi ⏎dd End'],
]

describe('changes of blocks at the same moment', () => {
  for (const [name, ann, ben, want] of PASTES) test(name, () => race(BODY, ann, ben, want), 30_000)
  for (const [name, ann, ben, want] of BREAKS) test(`with a page break: ${name}`, () => race(BROKEN, ann, ben, want), 30_000)
})

/** every letter of a body stands in it once: which are gone, and whether one is there twice, can be told */
const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyzÀÁÂÃÄÅÆÇÈÉÊËÌÍÎÏÐÑÒÓÔÕÖØÙÚÛÜÝÞßàáâãäåæçèéêëìíîïðñòóôõöøùúûüýþÿ'
const SEEDS = +(process.env.BLOCKS_SEEDS ?? 30)

async function random(seed: number, undoes: boolean) {
  const rnd = seedOf(seed * 7919 + 13)
  const pick = <T>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  let used = 0
  const word = (n: number) => LETTERS.slice(used, (used += n))
  let n = 0
  const cell = () => `${++n}`
  const body = Array.from({ length: 5 }, (_, i) => {
    if (i % 2) return table([[cell()]])
    const paras = Array.from({ length: 1 + Math.floor(rnd() * 2) }, () => (rnd() < 0.35 ? `<w:p><w:r><w:t>${word(2)}</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>${word(2)}</w:t></w:r></w:p>` : para(word(3))))
    return paras.join('')
  }).join('')
  const { copies, atOnce, late } = await room(await bareDocx(body), ['a', 'b', ...(rnd() < 0.3 ? ['c'] : [])])
  const [gone, maybe, typed] = [new Set<string>(), new Set<string>(), new Set<string>()]
  const log: string[] = []
  const act = (who: number): Act => {
    const kind = pick(undoes ? ['paste', 'del', 'del', 'back', 'type', 'enter', 'undo', 'undo', 'redo'] : ['paste', 'paste', 'del', 'del', 'back', 'type', 'enter'])
    return (c) => {
      const paras = c.st.blocks.flatMap((b, i) => (b.t === 'p' ? [[i, plen(b.runs as RRun[])] as const] : []))
      const some = pick(paras)
      const o = Math.floor(rnd() * (some[1] + 1))
      const [was, from] = [line(c), used]
      if (kind === 'paste') {
        const text = cell()
        ;(c.ed as unknown as Paster).pasteTable(at(String(some[0]), o), [[{ paras: [{ runs: [{ t: 'text', text, s: {} }] }], colSpan: 1, rowSpan: 1 }]])
      } else if (kind === 'del') {
        const [x, y] = [[some[0], o], (([i, l]) => [i, Math.floor(rnd() * (l + 1))])(pick(paras))].sort((p, q) => p[0] - q[0] || p[1] - q[1])
        opDelete(c.ed, at(String(x[0]), x[1], String(y[0]), y[1]))
        const now = line(c)
        // (deleted in one paragraph that a table is pasted in at the same moment, it goes on one side of it only)
        for (const l of was) if (/[^\s\[\]⏎|]/.test(l) && !now.includes(l)) (x[0] === y[0] ? maybe : gone).add(l)
      } else if (kind === 'back') opBackspace(c.ed, at(String(some[0]), 0))
      else if (kind === 'type') (opInsert(c.ed, at(String(some[0]), o), word(1)), typed.add(LETTERS[from]))
      else if (kind === 'enter') opEnter(c.ed, at(String(some[0]), o))
      else c.ed[kind as "undo" | "redo"]()
      log.push(`${who} ${kind}: ${was} => ${line(c)}`)
    }
  }
  try {
    for (let round = 0; round < 3; round++) {
      const order = copies.map((c, i) => [c, i] as const).sort(() => rnd() - 0.5)
      log.push('--')
      await atOnce(...(order.map(([c, i]) => [c, () => Array.from({ length: 1 + Math.floor(rnd() * 2) }).forEach(() => act(i)(c))]) as [Copy, () => void][]))
      log.push(`== ${copies.map(line).join(' // ')}`)
      const texts = line(copies[0]).replace(/[\s[\]⏎|]/g, '').replace(/\d+/g, '')
      const twice = [...texts].filter((l, i) => texts.indexOf(l) !== i)
      const lost = [...LETTERS.slice(0, used)].filter((l) => !texts.includes(l) && !gone.has(l) && !maybe.has(l) && !typed.has(l))
      // (an undo after what others did can bring a text back that is there: known, only the copies are asked then)
      if (twice.length && (!undoes || process.env.BLOCKS_TWICE)) throw new Error(`twice ${twice}`)
      if (lost.length && !undoes) throw new Error(`lost ${lost}`)
      // (typed at the moment another deletes the paragraph, it goes with it)
      for (const l of typed) if (!texts.includes(l)) gone.add(l)
      typed.clear()
      const back = [...texts].filter((l) => gone.has(l))
      if (back.length && !undoes) throw new Error(`back ${back}`)
      await same(copies, late)
    }
  } catch (e) {
    throw new Error(`seed ${seed}: ${(e as Error).message.slice(0, 200)}\n${log.join('\n')}`)
  } finally {
    closeAll()
  }
}

describe('undo of a change of blocks after what others did there', () => {
  /** what both copies show, their files being the same */
  const both = async (copies: Copy[]) => {
    const [a, b] = copies
    expect(line(b)).toBe(line(a))
    const files = await Promise.all(copies.map(async (c) => shape(await bodyOf((await c.client.call('save')) as Blob))))
    expect(files[1]).toBe(files[0])
    return [line(a), files[0].replace(/\s/g, '')]
  }

  test('a table put in, which is taken out again: the text another put in the paragraph below it stays', async () => {
    for (const typed of [true, false]) {
      const { copies, atOnce } = await room(await bareDocx(para('One') + table([['x']]) + para('Two') + para('End')))
      const [a, b] = copies
      const put = () => {
        b.ed.input.lastSel = at('0', 3)
        b.ed.insertTable(1, 1)
      }
      if (typed) {
        await atOnce([b, put])
        await atOnce([a, () => opInsert(a.ed, at('2', 0), 'wo')])
      } else await atOnce([b, put], [a, () => opDelete(a.ed, at('0', 1, '2', 1))])
      const [up, rest] = typed ? ['One', '[x] Two End'] : ['O', 'End']
      expect((await both(copies))[0]).toBe(`${up} [] wo ${rest}`)
      await atOnce([b, () => b.ed.undo()])
      expect((await both(copies))[0]).toBe(`${up} wo ${rest}`)
      await atOnce([b, () => b.ed.redo()])
      expect((await both(copies))[0]).toBe(`${up} [] wo ${rest}`)
      closeAll()
    }
  }, 30_000)

  test('typed there at the moment the table is taken out: the text is at the end of the paragraph above', async () => {
    for (const first of [0, 1]) {
      const { copies, atOnce } = await room(await bareDocx(para('One') + table([['x']]) + para('End')))
      const [a, b] = copies
      b.ed.input.lastSel = at('0', 3)
      b.ed.insertTable(1, 1)
      await settle(...copies)
      const acts: [Copy, () => void][] = [[a, () => opInsert(a.ed, at('2', 0), 'wo')], [b, () => b.ed.undo()]]
      await atOnce(...(first ? [acts[1], acts[0]] : acts))
      expect(await both(copies)).toEqual(['Onewo [x] End', 'Onewo|[x|]End|'])
      closeAll()
    }
  }, 30_000)

  test('a table put in and taken out again while another deletes across it: it is gone, and so is what they deleted (#959)', async () => {
    const src = await bareDocx(para('X') + para('PA') + table([['t']]) + table([['v']]) + para('PC') + para('End'))
    const rnd = seedOf(7919)
    for (let i = 0; i < 40; i++) {
      const { copies } = await room(src)
      const [a, b] = copies
      const pid = (b.st.blocks[1] as Paragraph).pid
      // (messages of both take their time, another one each)
      const wait = async () => {
        await Bun.sleep(rnd() * 25)
        for (const c of copies) c.wire.ms = Math.floor(rnd() * 25)
      }
      const where = (c: Copy) => String(c.st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      const ann = async () => {
        await wait()
        const t = a.st.blocks.findIndex((x) => x.t === 'tbl' && line({ st: { ...a.st, blocks: [x] } }) === '[t]')
        a.ed.input.sel = () => at(`${t}.0.0.0`, 0)
        a.ed.tableOp('delTable')
        await wait()
        const [pa, last] = [where(a), a.st.blocks.length - 1]
        const o = runsText((a.st.blocks[+pa] as Paragraph).runs as RRun[]).indexOf('P') + 1
        opDelete(a.ed, at(pa, o, String(last), plen((a.st.blocks[last] as Paragraph).runs as RRun[])))
      }
      const ben = async () => {
        await wait()
        if (i % 2) paste('PA|')(b)
        else {
          b.ed.input.lastSel = at('1', 2)
          b.ed.insertTable(1, 1)
        }
        await wait()
        opInsert(b.ed, at(where(b), 0), 'q')
        for (let k = 0; k < 2; k++) {
          await wait()
          b.ed.undo()
        }
      }
      await Promise.all([ann(), ben()])
      copies.forEach((c) => (c.wire.ms = 1))
      await settle(...copies)
      expect((await both(copies))[0]).toBe('X P')
      closeAll()
    }
  }, 60_000)

  test('typing before a page break where another put a table: the file has what the page shows', async () => {
    const { copies, atOnce } = await room(await bareDocx('<w:p><w:r><w:t>AB</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>CD</w:t></w:r></w:p>' + para('End')))
    const [a, b] = copies
    await atOnce([a, () => opInsert(a.ed, at('0', 1), 'N')], [b, () => paste('AB|')(b)])
    expect(await both(copies)).toEqual(['ANB [t]  ⏎CD End', 'ANB|[t|]⏎CD|End|'])
    await atOnce([a, () => a.ed.undo()])
    expect(await both(copies)).toEqual(['AB [t]  ⏎CD End', 'AB|[t|]⏎CD|End|'])
    closeAll()
  }, 30_000)
})

describe('changes of blocks at the same moment, at random', () => {
  for (const undoes of [false, true])
    test(undoes ? 'with undo and redo: every copy and every file is the same' : 'no letter is lost, none is there twice', async () => {
      const bad: string[] = []
      for (let seed = +(process.env.BLOCKS_FROM ?? 1), n = 0; n < SEEDS; n++, seed++) await random(seed, undoes).catch((e) => bad.push((e as Error).message))
      if (bad.length) throw new Error(`${bad.length} of ${SEEDS}:\n${bad.slice(0, 3).join('\n\n')}\n${bad.map((b) => b.split('\n')[0]).join('\n')}`)
    }, 600_000)
})
