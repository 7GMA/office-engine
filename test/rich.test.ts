import { describe, expect, test } from 'bun:test'
import { deleteRange, formatRange, insertText, normalize, prevBoundary, runsText, splitRuns, rebaseRuns, textDiff, type RRun } from '../src/react/edit/rich'

const t = (text: string, s: object = {}): RRun => ({ t: 'text', text, s })
const img: RRun = { t: 'img' }

describe('rich text ops', () => {
  test('insert inherits left style, objects count as one char', () => {
    const runs = [t('Hello ', { b: true }), img, t('world')]
    const r = insertText(runs, 6, 'big ')
    expect(runsText(r)).toBe('Hello big ￼world')
    expect(r[0]).toEqual(t('Hello big ', { b: true }))
    expect(runsText(insertText(runs, 7, '!'))).toBe('Hello ￼!world')
  })
  test('delete across runs merges equal neighbours', () => {
    const runs = [t('ab', { i: true }), t('cd'), t('ef', { i: true })]
    const r = deleteRange(runs, 1, 5)
    expect(r).toEqual([t('af', { i: true })])
  })
  test('format splits runs and records direct formatting', () => {
    const r = formatRange([t('abcdef')], 2, 4, { b: true }, { b: true })
    expect(r.map((x) => [x.text, (x.s as any).b ?? false])).toEqual([['ab', false], ['cd', true], ['ef', false]])
    expect(r[1].d).toEqual({ b: true })
  })
  test('split + normalize + graphemes', () => {
    const [l, r] = splitRuns([t('ab'), img, t('cd')], 3)
    expect([runsText(l), runsText(r)]).toEqual(['ab￼', 'cd'])
    expect(normalize([t(''), t('a'), t('b')])).toEqual([t('ab')])
    const s = 'café👍🏽'
    expect(prevBoundary(s, s.length)).toBe(4)
  })
})

describe('runs join only when they are alike in everything they hold', () => {
  const run = (text: string, more: object): RRun => ({ t: 'text', text, s: {}, ...more }) as RRun
  test('a deletion of text someone inserted does not join a plain deletion (an id left undefined does not stand for the insertion)', () => {
    const mine = { k: 'del', author: 'Ann', date: 'D', id: undefined }
    const ofTheirs = { k: 'del', author: 'Ann', date: 'D', ins: { k: 'ins', author: 'Bob', date: 'D' } }
    const out = normalize([run('This', { tc: mine }), run('ort', { tc: ofTheirs })])
    expect(out.map((r) => (r as { text: string }).text)).toEqual(['This', 'ort'])
    expect((out[1] as { tc?: { ins?: object } }).tc?.ins).toEqual({ k: 'ins', author: 'Bob', date: 'D' })
  })

  test('direct formatting: one key undefined on one side and another set on the other are not alike', () => {
    const out = normalize([run('a', { d: { b: true, i: undefined } }), run('b', { d: { b: true, u: 'single' } })])
    expect(out.length).toBe(2)
  })

  test('alike runs join, whatever object holds the same insertion, and an undefined key is no key', () => {
    const ins = () => ({ k: 'ins', author: 'Bob', date: 'D' })
    const out = normalize([run('a', { tc: { k: 'del', author: 'Ann', date: 'D', ins: ins() } }), run('b', { tc: { k: 'del', author: 'Ann', date: 'D', ins: ins(), id: undefined } })])
    expect(out.map((r) => (r as { text: string }).text)).toEqual(['ab'])
  })
})

describe('a change next to half of an emoji', () => {
  test('emoji that share a UTF-16 unit are replaced whole', () => {
    // 😀 and 😂 share the first unit, 😀 and 🨀 the last
    expect(textDiff('a😀b', 'a😂b')).toEqual({ at: 1, del: 2, ins: 2 })
    expect(textDiff('a😀b', 'a\u{1fa00}b')).toEqual({ at: 1, del: 2, ins: 2 })
    expect(textDiff('a😀b', 'a😂😀b')).toEqual({ at: 1, del: 0, ins: 2 })
    expect(textDiff('😀\n😀', '😀\n😂')).toEqual({ at: 3, del: 2, ins: 2 })
    expect(textDiff('', '😀')).toEqual({ at: 0, del: 0, ins: 2 })
  })
  test('undo after someone else made the text bold keeps the emoji in one run', () => {
    const r = rebaseRuns([t('a😂b', { b: true })], [t('a😂b')], [t('a😀b')])!
    expect(r.runs).toEqual([t('a', { b: true }), t('😀'), t('b', { b: true })])
  })
})

describe('text put in at the edge of a link (#220)', () => {
  const link = (text: string, lk = 'r:1', more: object = {}): RRun => ({ t: 'text', text, href: 'https://a.b', lk, s: { color: '#0563c1', u: 'single' }, src: [0, 1], ...more })
  const parts = (runs: RRun[]) => runs.map((r) => `${r.lk ? '[' : ''}${r.text}${r.lk ? ']' : ''}`).join('|')
  test('after its end and before its start it is not in the link; inside, it is', () => {
    const runs = [t('see '), link('here')]
    expect(parts(insertText(runs, 8, ' now'))).toBe('see |[here]| now')
    expect(parts(insertText(runs, 6, 'XX'))).toBe('see |[heXXre]')
    expect(parts(insertText([link('here')], 0, 'go '))).toBe('go |[here]')
    // between two links, in neither; between two runs of one, in it
    expect(parts(insertText([link('a'), link('b', 'r:2')], 1, '-'))).toBe('[a]|-|[b]')
    expect(parts(insertText([link('a', 'r:1', { s: { b: true } }), link('b')], 1, '-'))).toBe('[a-]|[b]')
  })
  test('it goes on with what was typed after the link before', () => {
    const once = insertText([t('see '), link('here')], 8, ' n')
    expect(parts(insertText(once, 10, 'ow'))).toBe('see |[here]| now')
  })
  test('it has the look of the text beside the link, and what the author set', () => {
    const typed = insertText([t('see ', { color: '#112233', sz: 12 }), link('here', 'r:1', { s: { sz: 12, b: true, color: '#0563c1', u: 'single' }, d: { b: true } })], 8, '!').at(-1)!
    expect(typed.s).toEqual({ color: '#112233', sz: 12, b: true, u: undefined })
    expect(typed.d).toEqual({ b: true, link: null })
    expect((insertText([link('here')], 4, '!', { s: { color: '#ff0000' }, d: { color: 'FF0000' } }).at(-1)!.s as { color: string }).color).toBe('#ff0000')
  })
  test('text typed over a part of the link stays in it', () => {
    expect(parts(insertText([t('see '), link('he')], 6, 'llo', undefined, undefined, 'r:1'))).toBe('see |[hello]')
    expect(parts(insertText([t('see ')], 4, 'there', undefined, undefined, 'r:1'))).toBe('see there')
  })
})
