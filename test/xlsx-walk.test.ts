/** Enter and Tab within a selected block (`walk.ts`) */
import { describe, expect, test } from 'bun:test'
import { nextCell, type Block } from '../src/react/xlsx/walk'

const name = ({ r, c }: { r: number; c: number }) => 'ABCDEFG'[c] + (r + 1)
/** B2:D4 */
const RECT = { r0: 1, c0: 1, r1: 3, c1: 3 }
const block = (o: Partial<Block> & { rows?: number[]; cols?: number[] } = {}): Block => ({
  rect: RECT, end: { r: (o.rect ?? RECT).r1, c: (o.rect ?? RECT).c1 }, merges: [],
  hidden: (axis, i) => !!(axis === 'row' ? o.rows : o.cols)?.includes(i), ...o,
})
/** the cells gone to from `from`, until one comes again */
const round = (b: Block, from: [number, number], down: boolean, back = false) => {
  const out: string[] = []
  let at = { r: from[0], c: from[1] }
  for (let i = 0; i < 30; i++) {
    at = nextCell(b, at, down, back)
    if (out.includes(name(at))) break
    out.push(name(at))
  }
  return out.join(' ')
}

describe('Enter and Tab go round the selected block', () => {
  test('down its columns, along its rows, and back', () => {
    expect(round(block(), [1, 1], true)).toBe('B3 B4 C2 C3 C4 D2 D3 D4 B2')
    expect(round(block(), [1, 1], false)).toBe('C2 D2 B3 C3 D3 B4 C4 D4 B2')
    expect(round(block(), [1, 1], true, true)).toBe('D4 D3 D2 C4 C3 C2 B4 B3 B2')
    expect(round(block(), [1, 1], false, true)).toBe('D4 C4 B4 D3 C3 B3 D2 C2 B2')
  })

  test('past hidden rows and columns', () => {
    const b = block({ rows: [2], cols: [3] })
    expect(round(b, [1, 1], true)).toBe('B4 C2 C4 B2')
    expect(round(b, [1, 1], false, true)).toBe('C4 B4 C2 B2')
    // nothing else shown: it stays
    expect(nextCell(block({ rows: [2, 3], cols: [2, 3] }), { r: 1, c: 1 }, true, false)).toEqual({ r: 1, c: 1 })
    expect(nextCell(block({ rows: [1, 2, 3] }), { r: 1, c: 1 }, false, true)).toEqual({ r: 1, c: 1 })
  })

  test('a merged cell is one cell, met once', () => {
    // C2:D3
    const b = block({ merges: [{ r0: 1, c0: 2, r1: 2, c1: 3 }] })
    expect(round(b, [1, 1], true)).toBe('B3 B4 C2 C4 D4 B2')
    expect(round(b, [1, 1], false)).toBe('C2 B3 B4 C4 D4 B2')
    expect(round(b, [1, 1], true, true)).toBe('D4 C4 C2 B4 B3 B2')
    expect(round(b, [1, 1], false, true)).toBe('D4 C4 B4 B3 C2 B2')
  })

  test('whole columns go on past the last row filled; back from their first cell is the last one filled', () => {
    const b = block({ rect: { r0: 0, c0: 1, r1: 3, c1: 1 }, end: { r: 1048575, c: 1 } })
    expect(nextCell(b, { r: 3, c: 1 }, true, false)).toEqual({ r: 4, c: 1 })
    expect(nextCell(b, { r: 0, c: 1 }, true, true)).toEqual({ r: 3, c: 1 })
    expect(nextCell(b, { r: 1048575, c: 1 }, true, false)).toEqual({ r: 0, c: 1 })
  })
})
