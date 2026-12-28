/** cells cut stay where they are until they are pasted: the paste moves them, in one step of undo (#202) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { getLocalHistory } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'

const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
/** what the view sends for a cut of `src` pasted with its top left at `to` */
const moves = (clip: XlsxClip, to: string): SheetOp => {
  const [d, g] = [range(to), clip.range]
  return { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
}
const cutPaste = async (o: Opened, src: string, to: string, from = 0, sheet = 0) => {
  const clip = (await o.engine.call('xlsx.copy', [from, range(src), true])) as XlsxClip
  return (await o.engine.call('xlsx.sheetOp', [sheet, moves(clip, to)])) as { history: { undo: number; redo: number }; recalc: number[] }
}
const shown = (o: Opened, ...refs: string[]) => Promise.all(refs.map((x) => o.shown(0, at(x).r, at(x).c)))
const open = async (spec: BookSpec) => openBook(await book(spec))

describe('a cut and paste', () => {
  test('is one step: Undo and Redo take the cells and what reads them there and back', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[1, { f: 'A1*2', v: 2 }]]) }] })
    await o.set(0, 'E9', 'before')
    const res = await cutPaste(o, 'A1', 'C1')
    expect(res.history).toEqual({ undo: 2, redo: 0 })
    expect([await shown(o, 'A1', 'B1', 'C1'), await o.formula(0, 0, 1)]).toEqual([['', '2', '1'], '=C1*2'])
    const undone = (await o.engine.call('xlsx.undo', [])) as { history: unknown }
    expect(undone.history).toEqual({ undo: 1, redo: 1 })
    expect([await shown(o, 'A1', 'B1', 'C1', 'E9'), await o.formula(0, 0, 1)]).toEqual([['1', '2', '', 'before'], '=A1*2'])
    expect(((await o.engine.call('xlsx.redo', [])) as { history: unknown }).history).toEqual({ undo: 2, redo: 0 })
    expect(await shown(o, 'A1', 'B1', 'C1')).toEqual(['', '2', '1'])
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'A1', 'C1', 'E9')).toEqual(['1', '', ''])
  })

  test('over some of its own cells, and to another sheet', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[1], [2], [3]]) }, { name: 'T', rows: rows([[{ f: 'S!A1+1', v: 2 }]]) }] })
    await cutPaste(o, 'A1:A2', 'A2')
    expect(await shown(o, 'A1', 'A2', 'A3')).toEqual(['', '1', '2'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'A1', 'A2', 'A3')).toEqual(['1', '2', '3'])
    await o.load(1)
    const res = await cutPaste(o, 'A1:A2', 'C1', 0, 1)
    // (the view reads the sheet the cells left again)
    expect(res.recalc).toContain(0)
    expect([await shown(o, 'A1', 'A2', 'A3'), await o.shown(1, 1, 2), await o.formula(1, 0, 0)]).toEqual([['', '', '3'], '2', '=C1+1'])
    await o.engine.call('xlsx.undo', [])
    expect([await shown(o, 'A1', 'A2'), await o.shown(1, 0, 2), await o.formula(1, 0, 0)]).toEqual([['1', '2'], '', '=S!A1+1'])
  })

  test('that is refused leaves the cells, and what can be undone and made again', async () => {
    const array = '<row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="C3"><f t="array" ref="C3:C4">3+4</f><v>7</v></c></row><row r="4"><c r="C4"><v>7</v></c></row>'
    const o = await open({ sheets: [{ name: 'S', rows: array }] })
    await o.set(0, 'E1', 'a')
    await o.set(0, 'E1', 'b')
    await o.engine.call('xlsx.undo', [])
    await expect(cutPaste(o, 'A1', 'C4')).rejects.toThrow('array formula')
    expect(await shown(o, 'A1', 'C4', 'E1')).toEqual(['5', '7', 'a'])
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, 'E1')).toEqual(['b'])
    // a whole array goes where some of its own cells are
    await cutPaste(o, 'C3:C4', 'C4')
    expect(await shown(o, 'C3', 'C4', 'C5')).toEqual(['', '7', '7'])
  })

  test('of cells with nothing in them is one step too, and takes no older one with it', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[1, 2]]) }] })
    await o.set(0, 'E1', 'typed')
    await cutPaste(o, 'D4', 'A1')
    expect(await shown(o, 'A1')).toEqual([''])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'A1', 'E1')).toEqual(['1', 'typed'])
  })
})

test('the oldest steps are forgotten: a cut and paste as one, never the clear alone', async () => {
  const o = await open({ sheets: [{ name: 'S', rows: rows([[1]]) }] })
  await cutPaste(o, 'A1', 'C1')
  for (let i = 0; i < 199; i++) await o.set(0, 'E5', String(i))
  while (await o.engine.call('xlsx.undo', []));
  expect(await shown(o, 'A1', 'C1', 'E5')).toEqual(['', '1', ''])
})

test('empty cells cut whose paste is refused: the step before stays', async () => {
  const array = '<row r="3"><c r="C3"><f t="array" ref="C3:C4">3+4</f><v>7</v></c></row><row r="4"><c r="C4"><v>7</v></c></row>'
  const o = await open({ sheets: [{ name: 'S', rows: array }] })
  await o.set(0, 'E1', 'typed')
  await expect(cutPaste(o, 'H8', 'C4')).rejects.toThrow('array formula')
  expect(await shown(o, 'E1')).toEqual(['typed'])
})

test('an edit that writes no cell says so, its Undo and Redo as well: the view keeps a cut through it', async () => {
  const o = await open({ sheets: [{ name: 'S', rows: rows([['h', 'x'], [1, 2], [3, 4]]) }, { name: 'T', rows: rows([[0]]) }] })
  type Res = { sheetwide?: boolean; sheets?: unknown[] } | null
  const call = (m: 'xlsx.sheetOp' | 'xlsx.undo' | 'xlsx.redo' | 'xlsx.bookOp', ...args: unknown[]) => o.engine.call(m, args) as Promise<Res>
  const layout: SheetOp[] = [
    { op: 'insertRows', at: 1, n: 1 }, { op: 'deleteRows', at: 1, n: 1 }, { op: 'insertCols', at: 1, n: 1 }, { op: 'deleteCols', at: 1, n: 1 },
    { op: 'hideRows', a: 1, b: 1, hidden: true }, { op: 'hideCols', a: 1, b: 1, hidden: true }, { op: 'gridlines', show: false }, { op: 'colWidth', c0: 0, c1: 0, px: 90 },
    { op: 'rowHeight', r0: 0, r1: 0, px: 40 }, { op: 'freeze', rows: 1, cols: 0 }, { op: 'filter', range: range('A1:B3') }, { op: 'filterBy', col: 0, shown: ['1'] }, { op: 'filter', range: null }, { op: 'filter', range: null },
  ]
  for (const op of layout) {
    expect([op.op, (await call('xlsx.sheetOp', 0, op))?.sheetwide]).toEqual([op.op, true])
    expect([op.op, (await call('xlsx.undo'))?.sheetwide, (await call('xlsx.redo'))?.sheetwide]).toEqual([op.op, true, true])
  }
  for (const op of [{ op: 'clear', range: range('A2') }, { op: 'merge', range: range('A2:B2') }, { op: 'fill', range: range('A2:A3'), dir: 'down' }] as SheetOp[]) {
    expect([op.op, (await call('xlsx.sheetOp', 0, op))?.sheetwide]).toEqual([op.op, undefined])
    expect([op.op, (await call('xlsx.undo'))?.sheetwide]).toEqual([op.op, undefined])
  }
  for (const op of [{ op: 'add' }, { op: 'rename', index: 1, name: 'U' }, { op: 'move', from: 0, to: 1 }, { op: 'duplicate', index: 0 }, { op: 'delete', index: 0 }]) expect((await call('xlsx.bookOp', op))?.sheets?.length).toBeGreaterThan(0)
})

describe('in a room', () => {
  const start = async (grid: Parameters<typeof rows>[0] | string) => {
    const file = await book({ sheets: [{ name: 'S', rows: typeof grid === 'string' ? grid : rows(grid) }, { name: 'T', rows: rows([[0]]) }] })
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      await client.call('xlsx.load', 1)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 2), room: 'r', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bo')]
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
      }
      expect(await b.client.call('collab.digest')).toBe((await a.client.call('collab.digest'))!)
    }
    await settle()
    const cells = async (sheet: number, ...refs: string[]) => {
      const all = await b.client.call('xlsx.block', sheet, 0, 40)
      return refs.map((x) => all.rows.find((r) => r.r === at(x).r)?.cells.find((c) => c[0] === at(x).c)?.[1] ?? '')
    }
    const end = () => [a, b].forEach((x) => (x.collab.close(), x.client.destroy()))
    return { a: a.client, b: b.client, settle, cells, end }
  }

  test('the others have it moved, and Undo takes it back in one step, also to another sheet', async () => {
    const { a, settle, cells, end } = await start([[1, { f: 'A1*2', v: 2 }]])
    for (const sheet of [0, 1]) {
      const clip = await a.call('xlsx.copy', 0, range('A1'), true)
      await settle()
      expect(await cells(0, 'A1', 'B1')).toEqual(['1', '2'])
      await a.call('xlsx.sheetOp', sheet, moves(clip, 'C5'))
      expect(getLocalHistory(a)).toEqual({ undo: 1, redo: 0 })
      await settle()
      expect([await cells(0, 'A1', 'B1'), await cells(sheet, 'C5')]).toEqual([['', '2'], ['1']])
      await a.call('xlsx.undo')
      expect(getLocalHistory(a)).toEqual({ undo: 0, redo: 1 })
      await settle()
      expect([await cells(0, 'A1', 'B1'), await cells(sheet, 'C5')]).toEqual([['1', '2'], ['']])
      await a.call('xlsx.redo')
      await settle()
      expect([await cells(0, 'A1', 'B1'), await cells(sheet, 'C5')]).toEqual([['', '2'], ['1']])
      await a.call('xlsx.undo')
      await settle()
    }
    end()
  })

  test('pasted while someone inserts rows above or types elsewhere: the cells cut are those that move', async () => {
    const { a, b, settle, cells, end } = await start([['top'], ['cut'], ['stays']])
    const clip = await a.call('xlsx.copy', 0, range('A2'), true)
    await Promise.all([b.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 }), b.call('xlsx.set', 0, [{ r: 9, c: 3, input: 'bo' }]), a.call('xlsx.sheetOp', 0, moves(clip, 'C1'))])
    await settle()
    expect((await cells(0, 'A3', 'A4', 'A5')).join()).toBe('top,,stays')
    expect(await cells(0, 'C1', 'C3')).toContain('cut')
    await a.call('xlsx.undo')
    await settle()
    expect((await cells(0, 'A3', 'A4', 'A5', 'C1', 'C3')).join()).toBe('top,cut,stays,,')
    end()
  })

  // (a room takes back what is among the last operations of its author, undos counted)
  for (const [edits, left] of [[147, '1,'], [148, ',1'], [149, ',1'], [150, ',1'], [199, ',1']] as const)
    test(`undone after ${edits} other edits: the cells are in one place or the other`, async () => {
      const { a, settle, cells, end } = await start([[1]])
      await a.call('xlsx.sheetOp', 0, moves(await a.call('xlsx.copy', 0, range('A1'), true), 'C1'))
      for (let i = 0; i < edits; i++) await a.call('xlsx.set', 0, [{ r: 4, c: 4, input: String(i) }])
      for (let i = 0; i < edits + 5; i++) await a.call('xlsx.undo')
      await settle()
      expect((await cells(0, 'A1', 'C1')).join()).toBe(left)
      for (let i = 0; i < 3; i++) await a.call('xlsx.redo')
      await settle()
      expect(await cells(0, 'A1', 'C1')).toEqual(['', '1'])
      end()
    })

  for (const seed of [3, 11, 27, 58])
    test(`cuts pasted, undone and made again among what someone else does: the copies end the same (seed ${seed})`, async () => {
      let x = seed
      const rand = (n: number) => (x = (x * 1664525 + 1013904223) % 4294967296) % n
      const { a, b, settle, end } = await start(Array.from({ length: 6 }, (_, r) => Array.from({ length: 5 }, (_, c) => (c === 4 ? { f: `SUM(A${r + 1}:C${r + 1})`, v: 0 } : r * 5 + c))))
      for (let i = 0; i < 40; i++) {
        const who = rand(2) ? a : b
        const [r, c] = [rand(6), rand(5)]
        const kind = rand(10)
        const no = () => null
        if (kind < 4) {
          const clip = await who.call('xlsx.copy', 0, { r0: r, c0: c, r1: r + rand(2), c1: c + rand(2) }, true)
          const to = `${'ABCDEFG'[rand(7)]}${rand(9) + 1}`
          void who.call('xlsx.sheetOp', rand(5) ? 0 : 1, moves(clip, to)).catch(no)
        } else if (kind < 6) void who.call('xlsx.set', 0, [{ r, c, input: rand(3) ? String(i) : '=A1+B2' }]).catch(no)
        else if (kind < 7) void who.call('xlsx.sheetOp', 0, { op: rand(2) ? 'insertRows' : 'deleteRows', at: r, n: 1 }).catch(no)
        else void who.call(rand(3) ? 'xlsx.undo' : 'xlsx.redo').catch(no)
        if (!rand(4)) await settle()
      }
      await settle()
      end()
    })

  test('refused: nobody sees anything change, and what could be made again still can', async () => {
    const { a, settle, cells, end } = await start([[1], [2]])
    await a.call('xlsx.set', 0, [{ r: 5, c: 0, input: 'x' }])
    await a.call('xlsx.undo')
    const was = getLocalHistory(a)
    const clip = await a.call('xlsx.copy', 0, range('A1:A2'), true)
    // (past the last column)
    await expect(a.call('xlsx.sheetOp', 0, { ...moves(clip, 'XFD1'), cells: [[[0, '1', 0], [0, '2', 0]]] } as SheetOp)).rejects.toThrow('do not fit')
    await settle()
    expect(await cells(0, 'A1', 'A2')).toEqual(['1', '2'])
    expect(getLocalHistory(a)).toEqual(was)
    await a.call('xlsx.redo')
    await settle()
    expect(await cells(0, 'A6')).toEqual(['x'])
    end()
  })

  test('refused over the cells cut themselves: they are put back', async () => {
    const array = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>5</v></c><c r="C1"><f t="array" ref="C1:C2">3+4</f><v>7</v></c></row><row r="2"><c r="C2"><v>7</v></c></row>'
    const { a, settle, cells, end } = await start(array)
    const clip = await a.call('xlsx.copy', 0, range('A1:B1'), true)
    await expect(a.call('xlsx.sheetOp', 0, moves(clip, 'B1'))).rejects.toThrow('array formula')
    await settle()
    expect(await cells(0, 'A1', 'B1', 'C1')).toEqual(['1', '5', '7'])
    expect(getLocalHistory(a)).toEqual({ undo: 0, redo: 0 })
    end()
  })
})
