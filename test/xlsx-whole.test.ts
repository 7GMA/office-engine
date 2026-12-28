import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { cutBy } from '../src/core/xlsx/whole'
import { MAX_COL, SheetData } from '../src/core/xlsx/workbook'
import { book, cell, openBook, rows, unzip, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = (list: [string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`

/** A1:A3 numbers, C1:C3 one array formula `{=A1:A3*2}`, E1:E3 numbers */
const ARRAY = `<row r="1">${cell('A1', 1)}<c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c>${cell('E1', 7)}</row>` + `<row r="2">${cell('A2', 2)}${cell('C2', 4)}${cell('E2', 8)}</row>` + `<row r="3">${cell('A3', 3)}${cell('C3', 6)}${cell('E3', 9)}</row>`

const open = async (spec: Parameters<typeof book>[0] = { sheets: [{ name: 'Data', rows: ARRAY }] }) => openBook(await book(spec))

/** a table on A1:C3 and a pivot table on B6:C9 (three row items and a total) */
const parts = async () => open(PARTS)
const PARTS: Parameters<typeof book>[0] = {
    sheets: [{ name: 'Data', rows: rows([['a', 'b', 'c'], [1, 2, 3], [4, 5, 6]]) + rows([[null, 'Row', 'Sum'], [null, 'x', 10], [null, 'y', 20], [null, 'Total', 30]], 5) }],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['table', '../tables/table1.xml'], ['pivotTable', '../pivotTables/pivotTable1.xml']]),
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:C3"><tableColumns count="3"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns></table>`,
      'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${NS}" name="P" cacheId="1"><location ref="B6:C9" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`,
      'xl/pivotTables/_rels/pivotTable1.xml.rels': rels([['pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml']]),
      'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition xmlns="${NS}"><cacheSource type="worksheet"><worksheetSource ref="A1:C3" sheet="Data"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>`,
    },
}

const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
const set = (o: Opened, cells: [number, number, string][]) => o.engine.call('xlsx.set', [0, cells.map(([r, c, input]) => ({ r, c, input }))]) as Promise<any>
const R = (r0: number, c0: number, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 })
const sheet = async (o: Opened) => (await o.save()).text('xl/worksheets/sheet1.xml')
const clip = (o: Opened, range: unknown) => o.engine.call('xlsx.copy', [0, range]) as Promise<any>

const ARRAY_PART = /part of an array formula/
const PIVOT = /part of a PivotTable/
const PIVOT_HELD = /selection holds a PivotTable/
/** the cells of the sheet as the file has them */
const data = async (o: Opened) => (await sheet(o)).match(/<sheetData>.*<\/sheetData>/s)![0]
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])

describe('an array formula over several cells is changed whole or not at all', () => {
  test('a part of it is not typed over, cleared, filled, pasted over or replaced; nothing changes', async () => {
    const o = await open()
    const before = await sheet(o)
    for (const r of [0, 1]) await expect(set(o, [[r, 2, '99']])).rejects.toThrow(ARRAY_PART)
    await expect(set(o, [[0, 2, '1'], [1, 2, '1']])).rejects.toThrow(ARRAY_PART)
    await expect(op(o, { op: 'clear', range: R(1, 0, 1, 4) })).rejects.toThrow(ARRAY_PART)
    await expect(op(o, { op: 'fill', range: R(1, 1, 1, 2), dir: 'right' })).rejects.toThrow(ARRAY_PART)
    const c = await clip(o, R(0, 4, 1, 4))
    await expect(op(o, { op: 'paste', range: R(1, 2, 2, 2), cells: c.cells, from: { sheet: c.sheet, r0: 0, c0: 4 } })).rejects.toThrow(ARRAY_PART)
    // (cut and paste: the cells cut leave their place)
    const part = await clip(o, R(1, 2))
    await expect(op(o, { op: 'paste', range: R(5, 5), cells: part.cells, from: { sheet: part.sheet, r0: 1, c0: 2 }, moved: true })).rejects.toThrow(ARRAY_PART)
    expect((await sheet(o)).match(/<sheetData>.*<\/sheetData>/s)![0]).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    expect(before).toContain('ref="C1:C3"')
  })

  test('nor sorted, merged, or cut by rows or columns inserted or deleted', async () => {
    const o = await open()
    await expect(op(o, { op: 'sort', range: R(0, 0, 2, 4), col: 4, desc: true })).rejects.toThrow(/cannot be sorted/)
    await expect(op(o, { op: 'merge', range: R(1, 2, 1, 3) })).rejects.toThrow(/array formula: they cannot be merged/)
    await expect(op(o, { op: 'merge', range: R(0, 2, 2, 2) })).rejects.toThrow(/cannot be merged/)
    await expect(op(o, { op: 'insertRows', at: 1, n: 1 })).rejects.toThrow(ARRAY_PART)
    await expect(op(o, { op: 'deleteRows', at: 0, n: 1 })).rejects.toThrow(ARRAY_PART)
    await expect(op(o, { op: 'deleteRows', at: 2, n: 5 })).rejects.toThrow(ARRAY_PART)
    expect((await sheet(o))).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    // (beside it, above it, and merging each row of its one column, which joins nothing)
    await op(o, { op: 'merge', range: R(0, 2, 2, 2), mode: 'across' })
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    await op(o, { op: 'insertCols', at: 2, n: 1 })
    expect(await sheet(o)).toContain('<f t="array" ref="D2:D4">')
  })

  test('typed over whole it is gone, a formula typed there later is of its own cell, and undo brings it back', async () => {
    const o = await open()
    await set(o, [[0, 2, '5'], [1, 2, '6'], [2, 2, '7']])
    expect(await sheet(o)).not.toContain('t="array"')
    await set(o, [[1, 2, '100']])
    await set(o, [[0, 2, '=A1']])
    const after = await sheet(o)
    expect(after).not.toContain('t="array"')
    expect(after).toContain('<v>100</v>')
    for (let i = 0; i < 3; i++) await o.engine.call('xlsx.undo', [])
    expect(await sheet(o)).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    await expect(set(o, [[1, 2, '1']])).rejects.toThrow(ARRAY_PART)
    await o.engine.call('xlsx.redo', [])
    expect(await sheet(o)).not.toContain('t="array"')
    await set(o, [[1, 2, '1']])
  })

  test('cleared whole (with cells that are empty), deleted whole, cut whole', async () => {
    const empty = `<row r="1"><c r="C1"><f t="array" ref="C1:D3">""</f></c></row>`
    const o = await open({ sheets: [{ name: 'Data', rows: empty }] })
    await op(o, { op: 'clear', range: R(0, 2, 2, 3) })
    expect(await sheet(o)).not.toContain('t="array"')
    const a = await open()
    await op(a, { op: 'deleteRows', at: 0, n: 3 })
    expect(await sheet(a)).not.toContain('t="array"')
    const b = await open()
    await op(b, { op: 'deleteCols', at: 2, n: 1 })
    expect(await sheet(b)).not.toContain('t="array"')
    const c = await open()
    const cut = await clip(c, R(0, 2, 2, 2))
    await op(c, { op: 'clear', range: R(0, 2, 2, 2), hidden: true })
    await op(c, { op: 'paste', range: R(0, 6), cells: cut.cells, from: { sheet: cut.sheet, r0: 0, c0: 2 }, moved: true })
    expect(await sheet(c)).toContain('<c r="G3"><v>6</v></c>')
  })

  test('a clear that leaves a filtered row of it is one of a part', async () => {
    const o = await open({ sheets: [{ name: 'Data', rows: ARRAY, tail: '<autoFilter ref="E1:E3"/>' }] })
    await op(o, { op: 'filterBy', col: 4, shown: ['8'] })
    await expect(op(o, { op: 'clear', range: R(0, 2, 2, 2) })).rejects.toThrow(ARRAY_PART)
    await op(o, { op: 'clear', range: R(0, 2, 2, 2), hidden: true })
  })

  test('a dynamic array and an array formula of one cell are cells like any', async () => {
    const o = await open({ sheets: [{ name: 'Data', rows: `<row r="1">${cell('A1', 1)}<c r="C1"><f t="array" ref="C1">SUM(A1:A2*2)</f><v>6</v></c></row>` + rows([[2]], 1) }] })
    await set(o, [[0, 4, '=A1:A2']])
    await set(o, [[1, 4, '5']])
    await set(o, [[0, 2, '7']])
  })
})

describe('undo of what was written over an array', () => {
  const C = (a: string, b: string, c: string): [number, number, string][] => [[0, 2, a], [1, 2, b], [2, 2, c]]
  const ways: [string, (o: Opened) => Promise<unknown>][] = [
    ['a spilling formula in every cell (Ctrl+Enter)', (o) => set(o, C('=A1:A3*5', '=A2:A4*5', '=A3:A5*5'))],
    ['a spilling formula in the first cell', (o) => set(o, C('=A1:A3*5', '', ''))],
    ['a spilling formula in another cell', (o) => set(o, C('', '=A1:A2*5', ''))],
    ['an ordinary formula in every cell', (o) => set(o, C('=A1*5', '=A2*5', '=A3*5'))],
    ['an ordinary formula in another cell', (o) => set(o, C('', '=A2*5', ''))],
    ['constants', (o) => set(o, C('1', '2', '3'))],
    ['the same formula and other constants', (o) => set(o, C('=A1:A3*2', '99', '98'))],
    ['the same formula in every cell', (o) => set(o, C('=A1:A3*2', '=A2:A4*2', '=A3:A5*2'))],
    ['a pasted block that spills', async (o) => {
      await set(o, [[0, 6, '=A1:A3*7']])
      const c = await clip(o, R(0, 6, 2, 6))
      await op(o, { op: 'paste', range: R(0, 2, 2, 2), cells: c.cells, from: { sheet: c.sheet, r0: 0, c0: 6 } })
    }],
  ]
  for (const [name, write] of ways) {
    test(`${name}: undone and redone twice, the array is what it was and what was written is what it was`, async () => {
      const o = await open()
      // (the column of the pasted block: put there first, so that it is in both states)
      if (name === 'a pasted block that spills') await set(o, [[0, 6, '=A1:A3*7']])
      const before = await data(o)
      await write(o)
      const after = await data(o)
      expect(after).not.toContain('<f t="array" ref="C1:C3">A1:A3*2<')
      for (let i = 0; i < 2; i++) {
        await undo(o)
        expect(await data(o)).toBe(before)
        await redo(o)
        expect(await data(o)).toBe(after)
      }
    })
  }

  test('constants a spilling formula was typed over, with its cells emptied, come back', async () => {
    const o = await open({ sheets: [{ name: 'Data', rows: rows([[1, null, 7], [2, null, 8], [3, null, 9]]) }] })
    const before = await data(o)
    await set(o, C('=A1:A3*5', '', ''))
    await undo(o)
    expect(await data(o)).toBe(before)
  })

  test('the array pasted onto itself stays one', async () => {
    const o = await open()
    const c = await clip(o, R(0, 2, 2, 2))
    await op(o, { op: 'paste', range: R(0, 2, 2, 2), cells: c.cells, from: { sheet: c.sheet, r0: 0, c0: 2 } })
    expect(await data(o)).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    await expect(set(o, [[1, 2, '1']])).rejects.toThrow(ARRAY_PART)
  })
})

describe('replace passes over results', () => {
  test('of an array formula, and replaces elsewhere; in formulas the array stays one', async () => {
    const o = await open({ sheets: [{ name: 'Data', rows: ARRAY.replace('<v>7</v>', '<v>4</v>') }] })
    await o.engine.call('xlsx.replace', [0, '4', '40'])
    expect(await data(o)).toContain('<c r="E1"><v>40</v></c>')
    expect(await data(o)).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    expect(await data(o)).toContain('<c r="C2"><v>4</v></c>')
    expect(await o.engine.call('xlsx.replace', [0, '6', '60', {}, { r: 2, c: 2 }])).toBeNull()
    await o.engine.call('xlsx.replace', [0, 'A1:A3', 'E1:E3', { formulas: true }])
    expect(await data(o)).toContain('<f t="array" ref="C1:C3">E1:E3*2</f>')
    await undo(o)
    expect(await data(o)).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    await redo(o)
    expect(await data(o)).toContain('<f t="array" ref="C1:C3">E1:E3*2</f>')
    // (the formula replaced by what is no formula: passed over)
    expect(await o.engine.call('xlsx.replace', [0, '=', '', { formulas: true }])).toBeNull()
  })

  test('in formulas finds and replaces what is typed, not the prefixes a file gives newer functions', async () => {
    const o = await open({ sheets: [{ name: 'Data', rows: rows([[{ f: '_xlfn.IFS(B1>1,2,TRUE,3)', v: 3 }, 1], [{ f: 'IFS(B1>1,2,TRUE,3)', v: 3 }], [{ f: 'IFS(B1>1,2,TRUE,3)+0', v: 3 }]]) }] })
    await set(o, [[3, 0, '=IFS(B1>1,2,TRUE,3)']])
    const found = async (q: string) => ((await o.engine.call('xlsx.find', [0, q, { formulas: true }])) as { r: number }[]).map((m) => m.r)
    expect([await found('=IFS('), await found('_xlfn')]).toEqual([[0, 1, 2, 3], []])
    await o.engine.call('xlsx.replace', [0, 'IFS(B1>1,', 'IFS(B1>0,', { formulas: true }])
    expect([await found('=IFS(B1>0,'), await found('B1>1')]).toEqual([[0, 1, 2, 3], []])
    expect((await data(o)).match(/<f>_xlfn\.IFS\(B1&gt;0,2,TRUE,3\)(?:\+0)?<\/f><v>2<\/v>/g)).toHaveLength(4)
  })

  test('in formulas keeps the prefix of a function it does not know', async () => {
    const o = await open({ sheets: [{ name: 'Data', rows: rows([[1, 2, { f: '_xlfn.ECMA.CEILING(A1,1)', v: 1 }, { f: '_xludf.MYFN(A1)', v: 1 }]]) }] })
    await o.engine.call('xlsx.replace', [0, 'A1', 'B1', { formulas: true }])
    const saved = await data(o)
    expect(saved).toContain('>_xlfn.ECMA.CEILING(B1,1)</f>')
    expect(saved).toContain('>_xludf.MYFN(B1)</f>')
  })

  test('of a pivot table, and replaces elsewhere', async () => {
    const o = await parts()
    await o.engine.call('xlsx.replace', [0, 'o', '0'])
    await set(o, [[0, 4, 'Total']])
    await o.engine.call('xlsx.replace', [0, 'Total', 'Sum'])
    expect(await data(o)).toContain('>Sum</t>')
    expect(await data(o)).toMatch(/<c r="B9" t="inlineStr"><is><t[^>]*>Total</)
  })
})

describe('a table and a pivot table', () => {
  test('cells of a table are typed, sorted and filled, not merged', async () => {
    const o = await parts()
    await expect(op(o, { op: 'merge', range: R(1, 0, 1, 1) })).rejects.toThrow(/part of a table/)
    await expect(op(o, { op: 'merge', range: R(2, 2, 3, 2) })).rejects.toThrow(/part of a table/)
    expect(await sheet(o)).not.toContain('<mergeCell ')
    await set(o, [[1, 0, '9']])
    await op(o, { op: 'sort', range: R(1, 0, 2, 2), col: 0 })
    await op(o, { op: 'merge', range: R(1, 4, 1, 5) })
    expect(await sheet(o)).toContain('<mergeCell ref="E2:F2"/>')
  })

  test('the cells of a pivot table are not typed over, cleared, filled, merged, sorted, split or removed', async () => {
    const o = await parts()
    const before = await sheet(o)
    await expect(set(o, [[6, 2, '999']])).rejects.toThrow(PIVOT)
    await expect(op(o, { op: 'clear', range: R(0, 2, 20, 2) })).rejects.toThrow(PIVOT)
    await expect(op(o, { op: 'fill', range: R(4, 2, 6, 2), dir: 'down' })).rejects.toThrow(PIVOT)
    await expect(op(o, { op: 'merge', range: R(5, 0, 5, 1) })).rejects.toThrow(PIVOT)
    await expect(op(o, { op: 'sort', range: R(5, 1, 7, 2), col: 2 })).rejects.toThrow(PIVOT)
    expect(await o.engine.call('xlsx.replace', [0, '10', '11'])).toBeNull()
    for (const x of [{ op: 'insertRows', at: 7, n: 1 }, { op: 'insertCols', at: 2, n: 1 }, { op: 'deleteRows', at: 7, n: 1 }, ]) await expect(op(o, x)).rejects.toThrow(PIVOT)
    for (const x of [{ op: 'deleteRows', at: 4, n: 8 }, { op: 'deleteCols', at: 1, n: 2 }, { op: 'clear', range: R(0, 0, 20, 5) }, { op: 'fill', range: R(4, 0, 9, 3), dir: 'down' }, { op: 'sort', range: R(5, 1, 8, 2), col: 2 }]) await expect(op(o, x)).rejects.toThrow(PIVOT_HELD)
    expect(await sheet(o)).toBe(before)
  })

  test('rows and columns inserted or deleted beside it move it, and it is guarded where it is then', async () => {
    const o = await parts()
    await op(o, { op: 'insertRows', at: 5, n: 1 })
    await op(o, { op: 'insertCols', at: 0, n: 1 })
    await op(o, { op: 'insertRows', at: 10, n: 1 })
    await expect(set(o, [[9, 3, '1']])).rejects.toThrow(PIVOT)
    await set(o, [[5, 2, '1'], [10, 2, '1'], [6, 1, '1']])
    await op(o, { op: 'deleteRows', at: 5, n: 1 })
    await set(o, [[9, 3, '1']])
    await expect(set(o, [[8, 3, '1']])).rejects.toThrow(PIVOT)
  })
})

describe('in a shared session', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function join(hub: CollabHub, name: string, file: Blob) {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(20)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'x', user: { name } })
    return { client, collab }
  }
  async function settle(cs: Collab[]) {
    for (let i = 0; i < 300; i++) {
      await sleep(10)
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const saved = async (client: DocumentClient) => (await unzip(await client.call('save'))).text('xl/worksheets/sheet1.xml')
  async function room(spec: Parameters<typeof book>[0]) {
    const hub = new CollabHub()
    const file = await book(spec)
    const a = await join(hub, 'Ann', file)
    const b = await join(hub, 'Bo', file)
    await settle([a.collab, b.collab])
    return { a: a.client, b: b.client, settled: () => settle([a.collab, b.collab]), rev: () => a.collab.session.rev }
  }

  test('a refused edit goes to nobody, rows and columns too, which others apply only once ordered', async () => {
    const t = await room(PARTS)
    const before = await saved(t.b)
    await expect(t.a.call('xlsx.set', 0, [{ r: 6, c: 2, input: '9' }])).rejects.toThrow(PIVOT)
    await expect(t.a.call('xlsx.sheetOp', 0, { op: 'merge', range: R(1, 0, 1, 1) })).rejects.toThrow(/part of a table/)
    await expect(t.a.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 7, n: 1 })).rejects.toThrow(PIVOT)
    await expect(t.a.call('xlsx.sheetOp', 0, { op: 'deleteCols', at: 2, n: 1 })).rejects.toThrow(PIVOT)
    await t.settled()
    expect(t.rev()).toBe(0)
    expect(await saved(t.a)).toBe(before)
    await t.a.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 4, n: 1 })
    await t.settled()
    await expect(t.b.call('xlsx.set', 0, [{ r: 9, c: 2, input: '9' }])).rejects.toThrow(PIVOT)
    expect(await saved(t.b)).toBe(await saved(t.a))
  })

  test('a spilling formula written over an array, undone: the array on every copy', async () => {
    const t = await room({ sheets: [{ name: 'Data', rows: ARRAY }] })
    const before = await saved(t.a)
    await t.a.call('xlsx.set', 0, ['=A1:A3*5', '', ''].map((input, r) => ({ r, c: 2, input })))
    await t.settled()
    const after = await saved(t.a)
    for (let i = 0; i < 2; i++) {
      await t.a.call('xlsx.undo')
      await t.settled()
      for (const c of [t.a, t.b]) expect(await saved(c)).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
      for (const c of [t.a, t.b]) expect(await saved(c)).toContain('<c r="C3"><v>6</v></c>')
      await t.a.call('xlsx.redo')
      await t.settled()
      for (const c of [t.a, t.b]) expect(await saved(c)).toBe(after)
    }
    expect(before).toContain('ref="C1:C3"')
  })

  test('an array typed over whole, then typed in by another: undoing does not bring back a part of it, on either copy', async () => {
    const t = await room({ sheets: [{ name: 'Data', rows: ARRAY }] })
    await expect(t.b.call('xlsx.set', 0, [{ r: 1, c: 2, input: '1' }])).rejects.toThrow(ARRAY_PART)
    await t.a.call('xlsx.set', 0, [0, 1, 2].map((r) => ({ r, c: 2, input: '5' })))
    await t.settled()
    await t.b.call('xlsx.set', 0, [{ r: 1, c: 2, input: '77' }])
    await t.settled()
    await t.a.call('xlsx.undo')
    await t.settled()
    const xml = await saved(t.a)
    expect(xml).toBe(await saved(t.b))
    expect(xml).not.toContain('t="array"')
    expect(xml).toContain('<v>77</v>')
  })

  test('an array typed over whole and undone is the array again on every copy', async () => {
    const t = await room({ sheets: [{ name: 'Data', rows: ARRAY }] })
    await t.a.call('xlsx.set', 0, [0, 1, 2].map((r) => ({ r, c: 2, input: '5' })))
    await t.settled()
    await t.a.call('xlsx.undo')
    await t.settled()
    for (const c of [t.a, t.b]) expect(await saved(c)).toContain('<f t="array" ref="C1:C3">A1:A3*2</f>')
    await expect(t.b.call('xlsx.set', 0, [{ r: 1, c: 2, input: '1' }])).rejects.toThrow(ARRAY_PART)
  })
})

describe('the cost of asking', () => {
  test('many cells over many arrays grow with their number, not with its square', () => {
    const time = (n: number) => {
      const d = new SheetData()
      const cells = []
      for (let r = 0; r < n; r++) {
        d.arrays.set(r * MAX_COL + 2, R(r, 2, r, 3))
        d.formulas.set(r * MAX_COL + 2, '1')
        cells.push({ r, c: 2, input: '' }, { r, c: 3, input: '' })
      }
      let best = Infinity
      for (let i = 0; i < 5; i++) {
        const t = performance.now()
        expect(cutBy(d, 'Data', { kind: 'cells', cells }, [], [])).toBeUndefined()
        best = Math.min(best, performance.now() - t)
      }
      return best
    }
    time(2000)
    // (eight times the arrays and the cells: compared pair by pair it would be 64 times the work)
    expect(time(40_000) / time(5000)).toBeLessThan(30)
  }, 60_000)
})
