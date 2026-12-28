import { describe, expect, test } from 'bun:test'
import { indentUnit, nextIndent, shiftLines, wholeLines } from '../src/core/indent'

describe('indentation of source text (#389)', () => {
  test('a file is indented by what its lines start with', () => {
    expect(indentUnit('')).toBe('  ')
    expect(indentUnit('a\nb\n')).toBe('  ')
    expect(indentUnit('if (a) {\n  b\n}\n')).toBe('  ')
    expect(indentUnit('def f():\n    if a:\n        b\n    c\n')).toBe('    ')
    expect(indentUnit('func f() {\n\ta()\n\tif b {\n\t\tc()\n\t}\n}\n')).toBe('\t')
    // a block comment's lines, one space in, are no level; nor are empty lines and CR ends of line
    expect(indentUnit('/**\n * a\n * b\n * c\n */\nx = {\n    y\n}\n')).toBe('    ')
    expect(indentUnit('/**\n * a\n * b\n */\nf() {\n\tx\n}\n')).toBe('\t')
    expect(indentUnit('a {\r\n\r\n    b\r\n}\r\n')).toBe('    ')
    // lines aligned with something on the line before them say less than those of the block
    expect(indentUnit('def f(a,\n      b):\n    x\n    y\n\ndef g(a,\n      b):\n    x\n')).toBe('    ')
    expect(indentUnit('if a:\n    b = [1,\n         2]\n')).toBe('    ')
  })

  test('whole lines are told from a part of one', () => {
    const t = 'one\ntwo\n'
    expect(wholeLines(t, 1, 1)).toBe(false)
    expect(wholeLines(t, 0, 2)).toBe(false)
    expect(wholeLines(t, 0, 3)).toBe(true)
    expect(wholeLines(t, 4, 7)).toBe(true)
    expect(wholeLines(t, 2, 5)).toBe(true)
  })

  const apply = (t: string, a: number, b: number, unit: string, out = false) => {
    const e = shiftLines(t, a, b, unit, out)
    if (!e) return null
    const next = t.slice(0, e.from) + e.text + t.slice(e.to)
    return [next.slice(0, e.start), next.slice(e.start, e.end), next.slice(e.end)].join('|')
  }

  test('lines go in a level: empty ones do not, nor the one a selection ends before', () => {
    expect(apply('a\nb\nc', 0, 3, '  ')).toBe('|  a\n  b|\nc')
    expect(apply('a\nb\nc', 0, 4, '\t')).toBe('|\ta\n\tb\n|c')
    expect(apply('a\n\nb', 0, 4, '  ')).toBe('|  a\n\n  b|')
    expect(apply('  ab\ncd', 3, 6, '    ')).toBe('      a|b\n    c|d')
  })

  test('lines go out a level, by what they have of it', () => {
    expect(apply('    a\n  b\nc', 0, 11, '    ', true)).toBe('|a\nb\nc|')
    expect(apply('\t\ta\n\tb', 2, 6, '\t', true)).toBe('\t|a\nb|')
    // a line indented the other way than the file
    expect(apply('\ta', 2, 2, '  ', true)).toBe('a||')
    expect(apply('      a', 7, 7, '\t', true)).toBe('  a||')
    // the caret inside the indentation taken away, and nothing to take
    expect(apply('    a', 1, 1, '    ', true)).toBe('||a')
    expect(apply('a\nb', 0, 3, '  ', true)).toBeNull()
    expect(apply('  ', 2, 2, '  ', true)).toBe('||')
  })

  test('a new line keeps the indentation, one level more where a block opens', () => {
    expect(nextIndent('  a', '  ', 'typescript')).toBe('  ')
    expect(nextIndent('  if (a) {', '  ', 'typescript')).toBe('    ')
    expect(nextIndent('\tf(', '\t', 'go')).toBe('\t\t')
    expect(nextIndent('def f():', '    ', 'python')).toBe('    ')
    expect(nextIndent('case 1:', '  ', 'typescript')).toBe('')
    expect(nextIndent('see [', '  ', 'markdown')).toBe('')
    expect(nextIndent('see (', '  ', undefined)).toBe('')
    expect(nextIndent('', '  ', 'json')).toBe('')
  })
})
