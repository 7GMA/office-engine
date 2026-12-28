/** Where the functions menu writes, what each formula covers, and how far a double click on the fill handle fills */
import { describe, expect, test } from 'bun:test'
import { book, openBook, type SheetSpec } from './xlsx-builder'

const A = (c: number) => String.fromCharCode(65 + c)
type V = number | string | null
/** a sheet of values from A1 on; `=…` is a formula with the value 1 */
const sheet = (rows: V[][], more: Partial<SheetSpec> = {}, hidden: number[] = []) =>
  book({
    sheets: [
      {
        name: 'S',
        rows: rows
          .map((row, r) => {
            const cells = row.map((v, c) => (v === null ? '' : typeof v === 'number' ? `<c r="${A(c)}${r + 1}"><v>${v}</v></c>` : v.startsWith('=') ? `<c r="${A(c)}${r + 1}"><f>${v.slice(1)}</f><v>1</v></c>` : `<c r="${A(c)}${r + 1}" t="inlineStr"><is><t>${v}</t></is></c>`))
            return `<row r="${r + 1}"${hidden.includes(r + 1) ? ' hidden="1"' : ''}>${cells.join('')}</row>`
          })
          .join(''),
        ...more,
      },
    ],
  })
const area = (ref: string) => {
  const [a, b = a] = ref.split(':')
  const at = (x: string) => ({ r: Number(x.slice(1)) - 1, c: x.charCodeAt(0) - 65 })
  return { r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c }
}
const totals = async (file: Promise<Blob>, ref: string, rows = false) => {
  const o = await openBook(await file)
  const got = await o.engine.call('xlsx.totals', [0, area(ref), rows])
  return (got as { r: number; c: number; of: ReturnType<typeof area> }[]).map((t) => `${A(t.c)}${t.r + 1}=${A(t.of.c0)}${t.of.r0 + 1}:${A(t.of.c1)}${t.of.r1 + 1}`).join(' ')
}
const LIST: V[][] = [['Item', 'Q1', 'Q2'], ['Pen', 10, 100], ['Ink', 20, 200], ['Pad', 30, 300]]

describe('the functions menu', () => {
  test('several columns: a total of its own under each (#622)', async () => {
    expect(await totals(sheet(LIST), 'B2:C4')).toBe('B5=B2:B4 C5=C2:C4')
    // (a column of names is not added up)
    expect(await totals(sheet(LIST), 'A2:C4')).toBe('B5=B2:B4 C5=C2:C4')
  })

  test('in the first row below where every one finds an empty cell; not in a merged cell', async () => {
    expect(await totals(sheet([...LIST, [null, 'keep']]), 'B2:C4')).toBe('B6=B2:B4 C6=C2:C4')
    expect(await totals(sheet([...LIST, [null, null, 'keep'], [null, 'too']]), 'B2:C4')).toBe('B7=B2:B4 C7=C2:C4')
    expect(await totals(sheet(LIST, { tail: '<mergeCells count="1"><mergeCell ref="A5:C5"/></mergeCells>' }), 'B2:C4')).toBe('B6=B2:B4 C6=C2:C4')
  })

  test('the empty row or column selected with the numbers takes the totals', async () => {
    expect(await totals(sheet(LIST), 'B2:C5')).toBe('B5=B2:B4 C5=C2:C4')
    expect(await totals(sheet(LIST), 'B2:D4')).toBe('D2=B2:C2 D3=B3:C3 D4=B4:C4 B5=B2:B4 C5=C2:C4 D5=D2:D4')
    // (a row of headings or a label has no total beside it, and does not stand in the way of the others)
    for (const head of [['Item', 'Q1', 'Q2'], ['Item', 'Q1', 'Q2', 'Total']]) {
      expect(await totals(sheet([head, ['North'], ...LIST.slice(1)]), 'A1:D5')).toBe('D3=A3:C3 D4=A4:C4 D5=A5:C5 B6=B1:B5 C6=C1:C5 D6=D1:D5')
    }
    // (the row of the totals is empty in that column too)
    expect(await totals(sheet([...LIST, [null, null, null, 'note']]), 'B2:D4')).toBe('D2=B2:C2 D3=B3:C3 D4=B4:C4 B6=B2:B4 C6=C2:C4 D6=D2:D4')
    // (nothing goes over what the column holds)
    expect(await totals(sheet([...LIST.slice(0, 3), ['Pad', 30, 300, 'note']]), 'B2:D4')).toBe('B5=B2:B4 C5=C2:C4')
  })

  test('whole columns and rows', async () => {
    expect(await totals(sheet(LIST), 'B1:B1048576')).toBe('B5=B1:B4')
    // (no total for every row of the sheet, for a column selected with them that is empty)
    expect(await totals(sheet(LIST), 'B1:D1048576', true)).toBe('B5=B1:B4 C5=C1:C4')
    expect(await totals(sheet(LIST), 'A2:Z2', true)).toBe('D2=A2:C2')
    expect(await totals(sheet(LIST), 'A2:Z3', true)).toBe('B5=B2:B3 C5=C2:C3')
  })

  test('cells of one row: one total at their end', async () => {
    expect(await totals(sheet(LIST), 'B2:C2')).toBe('D2=B2:C2')
    expect(await totals(sheet([['a', 1, 2, 'keep']]), 'B1:C1')).toBe('E1=B1:C1')
  })

  test('one cell: all the numbers above it, however long the column (#623); else those to its left', async () => {
    const long: V[][] = [['Qty'], ...Array.from({ length: 5000 }, () => [1])]
    expect(await totals(sheet(long), 'A5002')).toBe('A5002=A2:A5001')
    expect(await totals(sheet(LIST), 'D2')).toBe('D2=B2:C2')
    expect(await totals(sheet(LIST), 'E9')).toBe('')
    expect(await totals(sheet([[1, null], [2, '=A1']]), 'B3')).toBe('B3=B2:B2')
  })

  test('one merged cell is one cell', async () => {
    const merged = (ref: string) => ({ tail: `<mergeCells count="1"><mergeCell ref="${ref}"/></mergeCells>` })
    expect(await totals(sheet(LIST, merged('B5:C5')), 'B5:C5')).toBe('B5=B2:B4')
    expect(await totals(sheet(LIST, merged('D3:D4')), 'D3:D4')).toBe('D3=B3:C3')
  })

  test('past the rows a filter hides, which hold data of their own', async () => {
    const f = { tail: '<autoFilter ref="A1:C4"/>' }
    expect(await totals(sheet(LIST, f, [4]), 'B2:C3')).toBe('B5=B2:B3 C5=C2:C3')
  })

  test('nothing selected but empty cells: no formula is made up', async () => {
    expect(await totals(sheet(LIST), 'E2:F4')).toBe('')
  })
})

describe('double click on the fill handle (#606)', () => {
  const target = async (rows: V[][], ref: string, more?: Partial<SheetSpec>, hidden?: number[]) => {
    const o = await openBook(await sheet(rows, more, hidden))
    const r = (await o.engine.call('xlsx.fillTarget', [0, area(ref)])) as number | null
    return r === null ? null : r + 1
  }
  const beside = (b: Record<number, V>, n = 12): V[][] => Array.from({ length: n }, (_, i) => [`Item ${i + 1}`, b[i + 1] ?? null])

  test('it ends above the first cell further down that holds something', async () => {
    expect(await target(beside({ 1: 1 }), 'B1')).toBe(12)
    expect(await target(beside({ 1: 1, 7: 'keep' }), 'B1')).toBe(6)
    expect(await target(beside({ 1: 1, 7: '=A7' }), 'B1')).toBe(6)
    expect(await target(beside({ 1: 1, 3: 'keep' }), 'B1')).toBe(2)
    // (any of the columns filled)
    expect(await target(beside({ 1: 1 }).map((r, i) => [...r, i === 8 ? 5 : null]), 'B1:C1')).toBe(8)
  })

  test('a formula corrected at the top of its column goes over the old ones under it, not over what comes after a gap', async () => {
    const old = Object.fromEntries(Array.from({ length: 12 }, (_, i) => [i + 1, `=A${i + 1}`]))
    expect(await target(beside(old), 'B1')).toBe(12)
    expect(await target(beside({ 1: '=A1', 2: '=A2', 3: '=A3', 8: 'keep' }), 'B1')).toBe(7)
    // (each column by itself: the old formulas of one do not open the way over what the other holds)
    expect(await target(beside(old).map((r, i) => [...r, i === 0 ? 1 : i === 6 ? 'note' : null]), 'B1:C1')).toBe(6)
  })

  test('rows a filter hides are not filled: what they hold or lack ends nothing', async () => {
    const f = { tail: '<autoFilter ref="A1:B12"/>' }
    const old = Object.fromEntries(Array.from({ length: 12 }, (_, i) => [i + 1, i === 2 || i === 5 ? null : `=A${i + 1}`]))
    expect(await target(beside(old), 'B1', f, [3, 6])).toBe(12)
    expect(await target(beside({ 1: 1, 4: 'keep' }), 'B1', f, [4])).toBe(12)
    expect(await target(beside({ 1: 1, 2: 'keep', 4: 'keep' }), 'B1', f, [2])).toBe(3)
    // (hidden by hand, a row is filled like any other)
    expect(await target(beside({ 1: 1, 4: 'keep' }), 'B1', {}, [4])).toBe(3)
  })
})
