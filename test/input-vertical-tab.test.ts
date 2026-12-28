/** Plain text with vertical tabs (PowerPoint's and Word's line break within a paragraph) put into slides and documents (#882) */
import { describe, expect, test } from 'bun:test'
import { opInsert, type RichHost, type RichPara } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'

/** a host of paragraphs of plain text, `keeps`: they are lines of code */
function host(lines: string[], keeps = false) {
  let paras: RichPara[] = lines.map((text) => ({ runs: text ? [{ t: 'text', text } as RRun] : [] }))
  let at: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
  let steps = 0
  const h: RichHost = {
    para: (pa) => paras[Number(pa)],
    span: (a, b) => paras.slice(Number(a), Number(b) + 1).map((_, i) => String(Number(a) + i)),
    prev: (pa) => (Number(pa) ? String(Number(pa) - 1) : undefined),
    next: (pa) => (Number(pa) < paras.length - 1 ? String(Number(pa) + 1) : undefined),
    cmp: (a, b) => Number(a) - Number(b),
    withRuns: (p, runs) => ({ ...p, runs }),
    split: (_p, l, r) => [{ runs: l }, { runs: r }],
    join: (_a, _b, runs) => ({ runs }),
    keepsLines: () => keeps,
    replace(pas, next, sel) {
      paras = [...paras.slice(0, Number(pas[0])), ...next, ...paras.slice(Number(pas[0]) + pas.length)]
      at = sel
      steps++
    },
    undo() {},
    redo() {},
  }
  return { h, texts: () => paras.map((p) => runsText(p.runs)), at: () => at.f, steps: () => steps }
}
const caret = (o: number, pa = '0'): Sel => ({ a: { pa, o }, f: { pa, o } })

describe('a vertical tab in pasted text', () => {
  test('is a line break in the paragraph', () => {
    const t = host(['Styled'])
    opInsert(t.h, caret(6), ' North\vSouth')
    expect(t.texts()).toEqual(['Styled North\nSouth'])
    expect(t.at()).toEqual({ pa: '0', o: 18 })
    expect(t.steps()).toBe(1)
  })
  test('beside paragraph ends, several, and at the ends of the text', () => {
    const t = host(['ab'])
    opInsert(t.h, caret(1), '\v1\v\v2\r\n3\v4\r5\v')
    expect(t.texts()).toEqual(['a\n1\n\n2', '3\n4', '5\nb'])
    expect(t.at()).toEqual({ pa: '2', o: 2 })
  })
  test('over a selection of two paragraphs, and in code', () => {
    const t = host(['one', 'two'])
    opInsert(t.h, { a: { pa: '0', o: 2 }, f: { pa: '1', o: 1 } }, 'x\vy')
    expect(t.texts()).toEqual(['onx\nywo'])
    const c = host(['f()'], true)
    opInsert(c.h, caret(3), '\vg()\nh()')
    expect(c.texts()).toEqual(['f()\ng()\nh()'])
  })
})
