import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { countBlocks, countWords } from '../src/react/docx/count'

describe('Word word count', () => {
  test('each Chinese character counts as a word', () => {
    expect(countWords('中文测试文档')).toBe(6)
  })

  test('Chinese separates Latin runs instead of merging them', () => {
    expect(countWords('中文abc中文')).toBe(5)
    expect(countWords('Revenue grew 24% 中文增长')).toBe(7)
  })

  test('punctuation and full-width spaces are not words', () => {
    expect(countWords('中文，测试。　abc')).toBe(5)
    expect(countWords('')).toBe(0)
    expect(countWords('...  ...')).toBe(0)
  })

  test('supplementary-plane ideographs count once each', () => {
    expect(countWords('𠀀𠀁')).toBe(2)
  })

  test('non-CJK text keeps the old whitespace rule', () => {
    expect(countWords('hello, world')).toBe(2)
    expect(countWords('one\ttwo\nthree')).toBe(3)
  })
})

describe('the words of a document (#866)', () => {
  const p = (text: string, tc?: 'ins' | 'del') => ({ t: 'p', ps: {}, runs: [{ t: 'text', text, s: {}, ...(tc ? { tc: { k: tc } } : {}) }] }) as unknown as Block
  const tbl = (...cells: Block[][]) => ({ t: 'tbl', rows: [{ cells: cells.map((blocks) => ({ blocks })) }] }) as unknown as Block

  test('paragraphs, tables and tables in them; no tracked deletion, no section break', () => {
    const blocks = [p('one two'), { t: 'sect' } as Block, tbl([p('three')], [p('four five'), tbl([p('six')])]), p('gone now', 'del'), p('seven', 'ins'), p('')]
    expect(countBlocks(blocks, new WeakMap())).toBe(7)
    expect(countBlocks([], new WeakMap())).toBe(0)
  })

  test('counted again, only what changed is read', () => {
    const known = new WeakMap<Block, number>()
    let reads = 0
    const watched = (text: string) => {
      const b = p(text) as Block & { runs: unknown }
      const runs = b.runs
      Object.defineProperty(b, 'runs', { get: () => (reads++, runs) })
      return b as Block
    }
    const blocks = Array.from({ length: 50 }, (_, i) => watched(`word ${i}`))
    expect(countBlocks(blocks, known)).toBe(100)
    const once = reads
    blocks[7] = watched('one two three')
    blocks.splice(20, 1)
    expect(countBlocks(blocks, known)).toBe(99)
    expect(reads - once).toBe(once / 50)
  })
})
