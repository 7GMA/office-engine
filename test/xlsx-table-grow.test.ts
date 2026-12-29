/**
 * A table takes in what is typed beside it (#417): a row under it and a column right of it become the table's, a formula
 * typed into an empty column fills it, and Tab in the last cell adds a row. Each growth is a step of Undo of its own.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { CellInput, SheetOp, XlsxEditResult } from '../src/core/xlsx/types'
import { at, book, cell, openBook, rows, unzip, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

interface Spec {
  cells?: Record<string, string | number | { f: string } | { s: number; v?: number }>
  ref?: string
  columns?: string[]
  totals?: boolean
  /** attributes of `<table>` */
  attrs?: string
  /** after `<sheetData>`, before `<tableParts>` */
  tail?: string
  /** more in `<tableColumn>` of the column at this place */
  column?: Record<number, string>
}

const ITEMS = { A1: 'Item', B1: 'Qty', A2: 'Pen', B2: 2, A3: 'Ink', B3: 3, A4: 'Pad', B4: 4, D1: { f: 'SUM(List[Qty])' } }

function workbook({ cells = ITEMS, ref = 'A1:B4', columns = ['Item', 'Qty'], totals, attrs = '', tail = '', column = {} }: Spec = {}) {
  const rows = new Map<number, [number, string][]>()
  for (const [at_, v] of Object.entries(cells)) {
    const { r, c } = at(at_)
    const list = rows.get(r + 1) ?? []
    list.push([c, cell(at_, v as never)])
    rows.set(r + 1, list)
  }
  const xml = [...rows].sort((a, b) => a[0] - b[0]).map(([r, list]) => `<row r="${r}">${list.sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('')}</row>`).join('')
  const filter = ref.replace(/\d+$/, (n) => String(Number(n) - (totals ? 1 : 0)))
  return book({
    sheets: [{ name: 'Data', rows: xml, tail: `${tail}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>` }],
    styles: `<styleSheet xmlns="${NS}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="4" applyNumberFormat="1"/></cellXfs></styleSheet>`,
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="${ref}"${totals ? ' totalsRowCount="1"' : ''}${attrs}><autoFilter ref="${filter}"/><tableColumns count="${columns.length}">${columns.map((c, j) => `<tableColumn id="${j + 1}" name="${c}">${column[j] ?? ''}</tableColumn>`).join('')}</tableColumns></table>`,
    },
  })
}

const open = async (spec?: Spec) => openBook(await workbook(spec))
/** types `entries` (by cell) as a person does, one after the other */
async function type(o: Opened, ...entries: [string, string][]) {
  let res: any
  for (const [ref, input] of entries) res = await o.engine.call('xlsx.set', [0, [{ ...at(ref), input }], { grow: true }])
  return res
}
const op = (o: Opened, o2: SheetOp) => o.engine.call('xlsx.sheetOp', [0, o2])
const shown = (o: Opened, ...refs: string[]) => Promise.all(refs.map((ref) => o.shown(0, at(ref).r, at(ref).c)))
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])
/** the table's part of the saved file, and the file opened again */
async function saved(o: Opened) {
  const blob = (await o.engine.call('save', [])) as Blob
  const zip = await unzip(blob)
  const table = await zip.text('xl/tables/table1.xml')
  const attr = (name: string, of = table) => new RegExp(` ${name}="([^"]*)"`).exec(of)?.[1]
  return {
    table,
    sheet: await zip.text('xl/worksheets/sheet1.xml'),
    ref: attr('ref'),
    filter: /<autoFilter [^>]*ref="([^"]*)"/.exec(table)?.[1],
    count: Number(/<tableColumns count="(\d+)"/.exec(table)?.[1]),
    names: [...table.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1]),
    ids: [...table.matchAll(/<tableColumn id="([^"]*)"/g)].map((m) => Number(m[1])),
    again: await openBook(blob),
  }
}

describe('a row typed under a table', () => {
  test('is in the table and in the sums of it; one Undo gives the table back its size, the next takes the typing', async () => {
    const o = await open()
    await type(o, ['B5', '5'])
    expect(await shown(o, 'D1')).toEqual(['14'])
    let s = await saved(o)
    expect([s.ref, s.filter]).toEqual(['A1:B5', 'A1:B5'])
    expect(await shown(s.again, 'D1', 'B5')).toEqual(['14', '5'])
    await undo(o)
    expect(await shown(o, 'D1', 'B5')).toEqual(['9', '5'])
    expect((await saved(o)).ref).toBe('A1:B4')
    await undo(o)
    expect(await shown(o, 'D1', 'B5')).toEqual(['9', ''])
    await redo(o)
    await redo(o)
    expect(await shown(o, 'D1', 'B5')).toEqual(['14', '5'])
    s = await saved(o)
    expect(s.ref).toBe('A1:B5')
  })

  test('typed again after the growth was undone, the row holds something: it is not taken in; cleared and typed, it is', async () => {
    const o = await open()
    await type(o, ['B5', '5'])
    await undo(o)
    await type(o, ['B5', '6'])
    expect(await shown(o, 'D1')).toEqual(['9'])
    await type(o, ['B5', ''], ['B5', '6'])
    expect(await shown(o, 'D1')).toEqual(['15'])
  })

  test('not: two rows down, left or above, cleared, formatted, a sum of the column, a plain edit, a protected sheet', async () => {
    const o = await open()
    await type(o, ['B6', '5'], ['C6', '1'], ['B5', ''], ['B5', '=SUM(B2:B4)'])
    expect((await saved(o)).ref).toBe('A1:B4')
    await type(o, ['B5', ''], ['B5', '=SUBTOTAL(9,List[Qty])'])
    expect((await saved(o)).ref).toBe('A1:B4')
    const plain = await open()
    await plain.engine.call('xlsx.set', [0, [{ ...at('B5'), input: '5' }]])
    await plain.engine.call('xlsx.format', [0, { r0: 4, c0: 0, r1: 4, c1: 0 }, { b: true }])
    expect((await saved(plain)).ref).toBe('A1:B4')
    const locked = await open({ tail: '<sheetProtection sheet="1" formatCells="0"/>', cells: { ...ITEMS, B5: { s: 0 } } })
    await expect(type(locked, ['B5', '5'])).rejects.toThrow()
    // (above and left of a table that does not start at A1)
    const inset = await open({ cells: { B2: 'Item', C2: 'Qty', B3: 'Pen', C3: 2 }, ref: 'B2:C3' })
    await type(inset, ['C1', '1'], ['A3', '1'], ['A4', '1'])
    expect((await saved(inset)).ref).toBe('B2:C3')
  })

  test('not: a sum of the column that names its own sheet', async () => {
    const o = await open()
    await type(o, ['B5', '=SUM(Data!B2:B4)'])
    expect((await saved(o)).ref).toBe('A1:B4')
  })

  test('an operation that does not read is refused, and one that names more than there is takes what there is', async () => {
    const o = await open()
    const bad = [{ down: ['4', 4] }, { down: [4, '7'] }, { down: [3.5, 4] }, { down: [4, 1e9] }, { down: [5, 4] }, { right: [2, 20000] }, { calc: { r: 1, c: 1, f: 'SUM(((' } }, { calc: { r: 1.5, c: 1, f: '1' } }, { rows: [-1, 2] }]
    for (const x of bad) await expect(op(o, { op: 'table', table: 'List', ...x } as never)).rejects.toThrow()
    expect((await saved(o)).ref).toBe('A1:B4')
    // (a whole sheet named: no row and no column of it holds anything beside the table)
    await op(o, { op: 'table', table: 'List', right: [2, 16383] })
    await op(o, { op: 'table', table: 'List', down: [4, 1_048_575] })
    // (one empty row, which is what `Tab` adds)
    expect((await saved(o)).ref).toBe('A1:B5')
  })

  test('computes what reads the column again, and not the column', async () => {
    const rows = 300
    const cells: NonNullable<Spec['cells']> = { A1: 'Qty', B1: 'Twice', D1: { f: 'SUM(List[Twice])' } }
    for (let r = 2; r <= rows; r++) Object.assign(cells, { [`A${r}`]: 1, [`B${r}`]: { f: 'List[[#This Row],[Qty]]*2' } })
    const o = await open({ cells, ref: `A1:B${rows}`, columns: ['Qty', 'Twice'], column: { 1: '<calculatedColumnFormula>List[[#This Row],[Qty]]*2</calculatedColumnFormula>' } })
    await type(o, ['C9', ''])
    const calc = (o.engine as any).xed().wb.calc
    // (the formulas each pass is given to compute)
    const affected = calc.affected.bind(calc)
    let computed = 0
    calc.affected = (...a: unknown[]) => {
      const queue = affected(...a)
      computed += queue.length
      return queue
    }
    await type(o, [`A${rows + 1}`, '5'])
    expect(await shown(o, 'D1', `B${rows + 1}`)).toEqual([String((rows - 1) * 2 + 10), '10'])
    expect(computed).toBeLessThan(10)
    computed = 0
    await undo(o)
    expect(await shown(o, 'D1')).toEqual([String((rows - 1) * 2)])
    expect(computed).toBeLessThan(10)
  })

  test('not where a merged cell is in the way, nor for a table of a query, nor with a totals row', async () => {
    for (const spec of [{ tail: '<mergeCells count="1"><mergeCell ref="B5:C5"/></mergeCells>' }, { attrs: ' tableType="queryTable"' }, { totals: true, ref: 'A1:B4' }]) {
      const o = await open(spec)
      await type(o, ['B5', '5'])
      expect((await saved(o)).ref).toBe('A1:B4')
    }
  })

  test('gets the formats of the row above, the calculated formulas, and the rules that cover its column', async () => {
    const o = await open({
      cells: { A1: 'Item', B1: 'Qty', C1: 'Twice', A2: 'Pen', B2: { s: 1, v: 2000 }, C2: { f: 'List[[#This Row],[Qty]]*2' } },
      ref: 'A1:C2',
      columns: ['Item', 'Qty', 'Twice'],
      column: { 2: '<calculatedColumnFormula>List[[#This Row],[Qty]]*2</calculatedColumnFormula>' },
      tail: '<conditionalFormatting sqref="B2"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="B2"><formula1>0</formula1><formula2>9999</formula2></dataValidation></dataValidations>',
    })
    await type(o, ['B3', '3000'])
    expect(await shown(o, 'B3', 'C3')).toEqual(['3,000.00', '6000'])
    const s = await saved(o)
    expect(s.sheet).toContain('<conditionalFormatting sqref="B2:B3">')
    expect(s.sheet).toContain('sqref="B2:B3"><formula1>')
    await undo(o)
    const back = await saved(o)
    expect(back.ref).toBe('A1:C2')
    expect(back.sheet).toContain('<conditionalFormatting sqref="B2">')
    expect(await shown(o, 'B3', 'C3')).toEqual(['3000', ''])
  })

  test('cells cut and pasted under the table are taken in; cut from the row under it too', async () => {
    for (const from of ['A7', 'B5']) {
      const o = await open({ cells: { ...ITEMS, [from]: 'Tape', E1: { f: from } } })
      const g = at(from)
      const clip = (await o.engine.call('xlsx.copy', [0, { r0: g.r, c0: g.c, r1: g.r, c1: g.c }, true])) as { cells: never; sheet: string }
      await op(o, { op: 'paste', range: { r0: 4, c0: 0, r1: 4, c1: 0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r, c0: g.c }, moved: true, clears: true, grow: true })
      expect((await saved(o)).ref).toBe('A1:B5')
      expect([await o.shown(0, 4, 0), await o.shown(0, g.r, g.c)]).toEqual(['Tape', ''])
      // the growth is taken back first, then the move
      await o.engine.call('xlsx.undo', [])
      expect([(await saved(o)).ref, await o.shown(0, 4, 0)]).toEqual(['A1:B4', 'Tape'])
      await o.engine.call('xlsx.undo', [])
      expect([await o.shown(0, 4, 0), await o.shown(0, g.r, g.c)]).toEqual(['', 'Tape'])
    }
  })

  test('a pasted block of rows is taken in whole, as text and as cells; one wider than the table is not', async () => {
    const o = await open()
    const block: CellInput[] = [{ ...at('A5'), input: 'a' }, { ...at('B5'), input: '10' }, { ...at('B6'), input: '20' }]
    await o.engine.call('xlsx.set', [0, block, { grow: true }])
    expect(await shown(o, 'D1')).toEqual(['39'])
    await op(o, { op: 'paste', range: { r0: 6, c0: 1, r1: 7, c1: 1 }, cells: [[[0, 1, 0]], [[0, 2, 0]]], from: { sheet: '', r0: 0, c0: 0 }, grow: true })
    expect(await shown(o, 'D1')).toEqual(['42'])
    expect((await saved(o)).ref).toBe('A1:B8')
  })

  test('a formula with [@…] typed into the new row reads that row', async () => {
    const o = await open()
    await type(o, ['A5', '=[@Qty]&"x"'])
    const s = await saved(o)
    expect(s.ref).toBe('A1:B5')
    expect(s.sheet).toContain('List[[#This Row],[Qty]]')
    expect(await shown(s.again, 'A5')).toEqual(['x'])
  })
})

describe('a column typed beside a table (the second row of the issue)', () => {
  test('a header, then =[@Qty]*2 under it: a calculated column filled down', async () => {
    const o = await open()
    await type(o, ['C1', 'Twice'])
    await type(o, ['C2', '=[@Qty]*2'])
    expect(await shown(o, 'C2', 'C3', 'C4')).toEqual(['4', '6', '8'])
    const s = await saved(o)
    expect([s.ref, s.filter, s.count, s.names, s.ids]).toEqual(['A1:C4', 'A1:C4', 3, ['Item', 'Qty', 'Twice'], [1, 2, 3]])
    expect(s.table).toContain('<calculatedColumnFormula>List[[#This Row],[Qty]]*2</calculatedColumnFormula>')
    expect(await shown(s.again, 'C1', 'C4')).toEqual(['Twice', '8'])
    // a new row gets the formula
    await type(o, ['B5', '10'])
    expect(await shown(o, 'C5')).toEqual(['20'])
    await undo(o) // the growth
    await undo(o) // the typing
    await undo(o) // the fill
    expect(await shown(o, 'C2', 'C3')).toEqual(['4', ''])
    expect((await saved(o)).table).not.toContain('calculatedColumnFormula')
    await undo(o) // the formula
    await undo(o) // the column
    expect((await saved(o)).ref).toBe('A1:B4')
    expect(await shown(o, 'C1')).toEqual(['Twice'])
    await redo(o)
    await redo(o)
    await redo(o)
    expect(await shown(o, 'C2', 'C3', 'C4')).toEqual(['4', '6', '8'])
    expect((await saved(o)).names).toEqual(['Item', 'Qty', 'Twice'])
  })

  test('a value typed beside a data row names the column Column1; a header used already gets a number; a number is text', async () => {
    const o = await open()
    await type(o, ['C3', '7'])
    expect(await shown(o, 'C1', 'C3')).toEqual(['Column1', '7'])
    await type(o, ['D1', 'x'])
    // (D1 held the sum already: the column beside was not empty)
    expect((await saved(o)).ref).toBe('A1:C4')
    await undo(o)
    await undo(o)
    expect(await shown(o, 'C1')).toEqual([''])
    const twice = await open({ cells: { ...ITEMS, D1: '' } })
    await type(twice, ['C1', 'qty'], ['D1', '2026'])
    const s = await saved(twice)
    expect([s.ref, s.names]).toEqual(['A1:D4', ['Item', 'Qty', 'qty2', '2026']])
    expect(await shown(s.again, 'C1', 'D1')).toEqual(['qty2', '2026'])
  })

  test('not: a column that holds something beside the table', async () => {
    const o = await open({ cells: { ...ITEMS, C4: 'note' } })
    await type(o, ['C2', '1'])
    expect((await saved(o)).ref).toBe('A1:B4')
  })

  test('a formula typed over one cell of a column that has values does not fill it', async () => {
    const o = await open()
    await type(o, ['B3', '=1+1'])
    expect(await shown(o, 'B2', 'B4')).toEqual(['2', '4'])
    expect((await saved(o)).table).not.toContain('calculatedColumnFormula')
  })
})

describe('Tab in the last cell of a table', () => {
  const tab = (o: Opened) => o.engine.call('xlsx.addRow', [0, 'List']) as Promise<{ addedRow?: number } | null>

  test('adds a row under a free table; the layout says where Tab does that', async () => {
    const o = await open()
    const res = (await type(o, ['B4', '4'])) as any
    expect(res.layout).toBeUndefined()
    expect((await tab(o))?.addedRow).toBe(4)
    expect((await saved(o)).ref).toBe('A1:B5')
    expect(((await op(o, { op: 'gridlines', show: true })) as any).layout.tableEnds).toEqual([{ table: 'List', r: 4, c: 1, c0: 0 }])
  })

  // (an inserted row takes its neighbour's format and height, #359; a table's new row is given the format as well)
  test('the new row has the format of the row above once, inserted or not; only an inserted one its height', async () => {
    for (const below of [false, true]) {
      const o = await open({ cells: { ...ITEMS, B4: { s: 1, v: 4 }, ...(below ? { A5: 'below' } : {}) } })
      await op(o, { op: 'rowHeight', r0: 3, r1: 3, px: 40 })
      expect((await tab(o))?.addedRow).toBe(4)
      const { sheet } = await saved(o)
      expect(sheet.match(/<c r="B5"[^>]*>/g)).toEqual(['<c r="B5" s="1"/>'])
      expect(/<row r="5"[^>]*>/.exec(sheet)![0].includes('ht="30"')).toBe(below)
      await undo(o)
      if (below) await undo(o)
      expect((await saved(o)).sheet).not.toContain('<c r="B5"')
    }
  })

  test('over cells that hold something, a row of the sheet is inserted: nothing is written over', async () => {
    const o = await open({ cells: { ...ITEMS, A5: 'below', E9: 'aside' } })
    expect((await tab(o))?.addedRow).toBe(4)
    expect(await shown(o, 'A5', 'A6', 'E10')).toEqual(['', 'below', 'aside'])
    expect((await saved(o)).ref).toBe('A1:B5')
    await undo(o)
    await undo(o)
    expect(await shown(o, 'A5', 'E9')).toEqual(['below', 'aside'])
    expect((await saved(o)).ref).toBe('A1:B4')
  })

  test('none where the inserted row would part what stands beside the table', async () => {
    for (const beside of ['E4', 'E5']) {
      const o = await open({ cells: { ...ITEMS, A5: 'below', [beside]: 'aside' } })
      expect(await tab(o)).toBeNull()
      expect((await saved(o)).ref).toBe('A1:B4')
      expect(await shown(o, 'A5', beside)).toEqual(['below', 'aside'])
    }
    // (the row under the table is free: nothing is inserted, what is beside it stays where it is)
    const free = await open({ cells: { ...ITEMS, E5: 'aside' } })
    expect((await tab(free))?.addedRow).toBe(4)
    expect(await shown(free, 'E5')).toEqual(['aside'])
  })

  test('nothing follows an entry that is refused; an accepted one is followed by the row', async () => {
    const o = await open({ cells: { ...ITEMS, A5: 'below' }, tail: '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B4"><formula1>"1,2,3,4"</formula1></dataValidation></dataValidations>' })
    const enter = (input: string) => o.engine.call('xlsx.set', [0, [{ ...at('B4'), input }], { grow: true, validate: true, addRow: 'List' }]) as Promise<{ addedRow?: number }>
    await expect(enter('500')).rejects.toThrow()
    expect((await saved(o)).ref).toBe('A1:B4')
    expect(await shown(o, 'A5', 'B4')).toEqual(['below', '4'])
    expect((await enter('2')).addedRow).toBe(4)
    expect(await shown(o, 'A5', 'A6', 'B4')).toEqual(['', 'below', '2'])
    expect((await saved(o)).ref).toBe('A1:B5')
  })

  test('with a totals row the new row goes above it, with the calculated formula', async () => {
    const o = await open({
      cells: { A1: 'Item', B1: 'Qty', A2: 'Pen', B2: { f: '1+1' }, A3: 'Total', B3: { f: 'SUBTOTAL(109,List[Qty])' } },
      ref: 'A1:B3',
      totals: true,
      column: { 1: '<calculatedColumnFormula>1+1</calculatedColumnFormula>' },
    })
    await tab(o)
    expect(await shown(o, 'B3', 'A4', 'B4')).toEqual(['2', 'Total', '4'])
    const s = await saved(o)
    expect([s.ref, s.filter]).toEqual(['A1:B4', 'A1:B3'])
  })
})

// ---------------------------------------------------------------- rooms

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

async function join(hub: CollabHub, name: string, src: Blob, latency: () => number = () => 0, base?: number) {
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('xlsx.load', 0)
  await sleep(10)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'x', user: { name }, ...(base !== undefined ? { base } : {}) })
  await settle([collab])
  return { client, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** what the copies must agree on: each cell's text and formula, and what the saved parts say of the table */
async function state(client: DocumentClient) {
  await client.call('xlsx.load', 0)
  const blk = await client.call('xlsx.block', 0, 0, 60)
  const cells: string[] = []
  const text = new Map<string, string>()
  for (const row of blk.rows)
    for (const [c, shown] of row.cells) {
      const d = await client.call('xlsx.cell', 0, row.r, c)
      if (!shown && !d?.formula) continue
      text.set(`${row.r},${c}`, shown)
      // (a formula sorted into a table keeps `[@Qty]` as typed in memory, a saved copy names the table: one formula)
      cells.push(`${row.r},${c}:${shown}:${(d?.formula ?? '').replaceAll('List[@', '[@')}`)
    }
  const blob = await client.call('save')
  const zip = await unzip(blob)
  const table = zip.has('xl/tables/table1.xml') ? await zip.text('xl/tables/table1.xml') : ''
  const sheet = await zip.text(client.info.xlsx!.sheets[0].path)
  const parts = [table, ...[...sheet.matchAll(/<(?:conditionalFormatting|dataValidation) [^>]*>/g)].map((m) => m[0])]
  // the parts and the cells say one thing of the table
  const ref = /<table [^>]* ref="([A-Z]+\d+):([A-Z]+\d+)"/.exec(table)
  if (ref) {
    const [a, b] = [at(ref[1]), at(ref[2])]
    const names = [...table.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1])
    expect(names.length).toBe(b.c - a.c + 1)
    expect(Number(/<tableColumns count="(\d+)"/.exec(table)![1])).toBe(names.length)
    expect(new Set(names.map((n) => n.toLowerCase())).size).toBe(names.length)
    expect(new Set([...table.matchAll(/<tableColumn id="(\d+)"/g)].map((m) => m[1])).size).toBe(names.length)
    if (!/headerRowCount="0"/.test(table)) expect(names).toEqual(names.map((_, i) => text.get(`${a.r},${a.c + i}`) ?? ''))
    expect(/<autoFilter [^>]*ref="([^"]*)"/.exec(table)?.[1]).toBe(`${ref[1]}:${ref[2]}`)
  }
  return { cells, parts }
}

async function same(copies: Copy[]) {
  await settle(copies.map((c) => c.collab))
  const states = []
  for (const c of copies) states.push(await state(c.client))
  for (const s of states.slice(1)) expect(s).toEqual(states[0])
  return states[0]
}

describe('rooms: tables that grow', () => {
  const two = async (latency: () => number = () => 1, spec?: Spec) => {
    const hub = new CollabHub()
    const src = await workbook(spec)
    return { hub, src, a: await join(hub, 'A', src, latency), b: await join(hub, 'B', src, latency) }
  }
  const typed = (c: Copy, ref: string, input: string) => c.client.call('xlsx.set', 0, [{ ...at(ref), input }], { grow: true })

  test('two grow the table at once: a row and a column; one inserts rows above; what each typed is kept', async () => {
    const r = await two()
    await Promise.all([typed(r.a, 'B5', '5'), typed(r.b, 'C1', 'Note')])
    let s = await same([r.a, r.b])
    expect(s.parts[0]).toContain('ref="A1:C5"')
    await Promise.all([typed(r.a, 'B6', '6'), r.b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 2 })])
    s = await same([r.a, r.b])
    expect(s.parts[0]).toContain('ref="A1:C8"')
    await Promise.all([typed(r.a, 'B9', '7'), typed(r.b, 'A9', 'seven'), typed(r.b, 'B9', '70')])
    s = await same([r.a, r.b])
    expect(s.parts[0]).toContain('ref="A1:C9"')
    expect(s.cells.join()).toContain('8,0:seven')
  })

  test('undo and redo of a growth in a room, also after rows were inserted by another', async () => {
    const r = await two(() => 1, { tail: '<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>' })
    // (a row and then a column, each undone below)
    await typed(r.a, 'B5', '5')
    await typed(r.a, 'C2', '=[@Qty]*2')
    await same([r.a, r.b])
    await r.b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
    await same([r.a, r.b])
    const c = await join(r.hub, 'C', r.src)
    await r.a.client.call('xlsx.undo')
    let s = await same([r.a, r.b, c])
    expect(s.parts[0]).toContain('ref="A2:B6"')
    expect(s.parts[0]).not.toContain('calculatedColumnFormula')
    await r.a.client.call('xlsx.redo')
    s = await same([r.a, r.b, c])
    expect(s.parts[0]).toContain('ref="A2:C6"')
    expect(s.parts[0]).toContain('calculatedColumnFormula')
    // the growth by a row, under the column's and the typing
    for (let i = 0; i < 4; i++) await r.a.client.call('xlsx.undo')
    s = await same([r.a, r.b, c])
    expect(s.parts.join()).toContain('ref="A2:B5"')
    expect(s.parts.join()).toContain('sqref="B3:B5"')
  })

  const columns = async (c: Copy) => {
    const table = await (await unzip((await c.client.call('save')) as Blob)).text('xl/tables/table1.xml')
    const [a, b] = / ref="([A-Z]+\d+):([A-Z]+\d+)"/.exec(table)!.slice(1).map(at)
    return { a, b, ref: / ref="([^"]*)"/.exec(table)![1], names: [...table.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1]) }
  }
  const formula = async (c: Copy, ref: string) => (await c.client.call('xlsx.cell', 0, at(ref).r, at(ref).c))?.formula ?? ''

  test('a column another formula names stays when its growth is undone, and Undo goes on to the entry', async () => {
    const r = await two()
    await typed(r.a, 'C2', 'note')
    await same([r.a, r.b])
    await typed(r.b, 'F1', '=COUNTA(List[Column1])')
    await same([r.a, r.b])
    await r.a.client.call('xlsx.undo')
    await same([r.a, r.b])
    expect(await formula(r.b, 'F1')).toBe('=COUNTA(List[Column1])')
    expect((await columns(r.a)).ref).toBe('A1:C4')
    // (one press: the value typed is gone, though the column stays)
    expect((await state(r.b.client)).cells.some((c) => c.startsWith('1,2:'))).toBe(false)
    await r.a.client.call('xlsx.redo')
    await same([r.a, r.b])
    expect((await state(r.b.client)).cells).toContain('1,2:note:')
  })

  test('a column another inserted into the table is not taken along by the undo of a growth', async () => {
    const r = await two()
    await typed(r.a, 'C1', 'Note')
    await same([r.a, r.b])
    await r.b.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 2, n: 1 })
    await same([r.a, r.b])
    await typed(r.b, 'C2', 'mine')
    await same([r.a, r.b])
    await r.a.client.call('xlsx.undo')
    await same([r.a, r.b])
    let t = await columns(r.b)
    expect([t.ref, t.names]).toEqual(['A1:C4', ['Item', 'Qty', 'Column4']])
    await r.a.client.call('xlsx.redo')
    await same([r.a, r.b])
    t = await columns(r.b)
    expect([t.ref, t.names]).toEqual(['A1:D4', ['Item', 'Qty', 'Column4', 'Note']])
  })

  test('rows inserted right under the table while a row is typed there: the table does not take them in', async () => {
    const hub = new CollabHub()
    const src = await workbook()
    const a = await join(hub, 'A', src, () => 40)
    const b = await join(hub, 'B', src, () => 1)
    await Promise.all([b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 4, n: 5 }), typed(a, 'B5', '5')])
    const s = await same([a, b])
    expect(s.parts[0]).toContain('ref="A1:B4"')
    expect(s.cells.join()).toContain('9,1:5')
  })

  test('Tab in a room: the row is in every copy', async () => {
    const r = await two(() => 1, { cells: { ...ITEMS, A5: 'below' } })
    await r.a.client.call('xlsx.addRow', 0, 'List')
    const s = await same([r.a, r.b])
    expect(s.parts[0]).toContain('ref="A1:B5"')
    expect(s.cells.join()).toContain('5,0:below')
  })

  test('random growths, formulas that name the columns, rows and columns, undo and redo: nobody’s formula reads #REF!', async () => {
    let kept = 0
    for (let seed = 1; seed <= Number(process.env.GROW_SEEDS ?? 40); seed++) {
      const random = lcg(seed + 7)
      const pick = (n: number) => Math.floor(random() * n)
      const r = await two()
      const copies = [r.a, r.b]
      for (let i = 0; i < 40; i++) {
        const who = copies[pick(2)]
        const call = who.client.call.bind(who.client)
        const t = await columns(who)
        const x = random()
        const set = (row: number, col: number, input: string) => call('xlsx.set', 0, [{ r: row, c: col, input }], { grow: true })
        const run = (p: Promise<unknown>) => p.catch(() => {})
        if (x < 0.22) await run(set(t.a.r, t.b.c + 1, `H${i}`))
        else if (x < 0.3) await run(set(t.b.r + 1, t.a.c + pick(t.names.length), `${i}`))
        // (not the `Column1` of an inserted column: the inserter's Undo deletes it, which is a delete)
        else if (x < 0.5) await run(set(20 + pick(20), 12, `=COUNTA(List[${t.names.filter((n) => !/^Column\d+$/.test(n))[pick(t.names.length)] ?? 'Qty'}])`))
        else if (x < 0.56) await run(call('xlsx.sheetOp', 0, { op: 'insertCols', at: pick(t.b.c + 2), n: 1 }))
        else if (x < 0.6) await run(call('xlsx.sheetOp', 0, { op: 'insertRows', at: pick(t.b.r + 2), n: 1 }))
        else if (x < 0.64) await run(call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 1 + pick(t.b.r + 1), n: 1 }))
        else if (x < 0.68) {
          // (a column somebody's formula names is not deleted: that delete would be what makes it #REF!)
          const col = pick(t.names.length)
          const texts = (await state(who.client)).cells.join()
          if (t.names.length > 1 && !texts.includes(`[${t.names[col]}]`)) await run(call('xlsx.sheetOp', 0, { op: 'deleteCols', at: t.a.c + col, n: 1 }))
        } else if (x < 0.9) await run(call('xlsx.undo'))
        else await run(call('xlsx.redo'))
        await settle(copies.map((c) => c.collab))
        const s = await state(who.client)
        // (a table whose last data row was deleted reads `#REF!` by that delete: its formulas' text is looked at)
        const now = await columns(who)
        const empty = now.b.r === now.a.r
        expect({ seed, i, broken: s.cells.filter((c) => /:=.*#REF!/.test(c) || (!empty && c.includes(':#REF!:'))) }).toEqual({ seed, i, broken: [] })
      }
      await same(copies)
      // (the case came up: a column a formula names is there although its growth was taken back)
      kept += r.hub.rooms.get('x')!.log.flatMap((b) => b.ops as { t: string }[]).filter((o) => o.t === 'revert').length
      for (const c of copies) {
        c.collab.close()
        c.client.destroy()
      }
    }
    expect(kept).toBeGreaterThan(0)
  }, 600_000)

  test('random edits under and beside a table against sorts, rows and columns, undo and redo: every copy ends alike', async () => {
    let grew = 0
    for (let seed = 1; seed <= Number(process.env.GROW_SEEDS ?? 8); seed++) {
      const random = lcg(seed)
      const delay = lcg(seed + 1000)
      const pick = (n: number) => Math.floor(random() * n)
      const hub = new CollabHub()
      const src = await workbook({ tail: '<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="B2:B4"><formula1>0</formula1><formula2>9999</formula2></dataValidation></dataValidations>' })
      const lag = () => Math.floor(delay() * 5)
      const copies = [await join(hub, 'A', src, lag), await join(hub, 'B', src, lag)]
      const done: Promise<unknown>[] = []
      // (refused where it is made: a sort over a header, a name taken…)
      const run = (p: Promise<unknown>) => done.push(p.catch((e: Error) => expect(e.message).not.toContain('undefined')))
      const step = (who: Copy, i: number) => {
        const x = random()
        const r = pick(9)
        const c = pick(4)
        const call = who.client.call.bind(who.client)
        const input = () => [`${i}`, `w${i}`, '=1+1', '=[@Qty]*2', '', 'Qty', '=SUM(List[Qty])', `=COUNTA(List[w${pick(i + 1)}])`][pick(8)]
        if (x < 0.4) return run(call('xlsx.set', 0, [{ r, c, input: input() }], { grow: true }))
        if (x < 0.45) return run(call('xlsx.set', 0, [{ r, c, input: `${i}` }, { r: r + 1, c, input: `p${i}` }], { grow: true }))
        if (x < 0.55)
          return run(call('xlsx.addRow', 0, 'List'))
        if (x < 0.6) return run(call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 1 + pick(5), c1: 1 }, col: 1, desc: random() < 0.5 }))
        if (x < 0.66) return run(call('xlsx.sheetOp', 0, { op: random() < 0.6 ? 'insertRows' : 'deleteRows', at: r, n: 1 + pick(2) }))
        if (x < 0.71) return run(call('xlsx.sheetOp', 0, { op: random() < 0.6 ? 'insertCols' : 'deleteCols', at: c, n: 1 }))
        if (x < 0.84) return run(call('xlsx.undo'))
        if (x < 0.91) return run(call('xlsx.redo'))
        if (x < 0.93) return run(call('xlsx.bookOp', { op: 'rename', index: 0, name: `S${i}` }))
        return run(call('xlsx.set', 0, [{ r, c, input: input() }]))
      }
      let i = 0
      const play = async (steps: number) => {
        for (let k = 0; k < steps; k++, i++) {
          step(copies[pick(copies.length)], i)
          if (random() < 0.5) await sleep(pick(4))
        }
        await Promise.all(done)
      }
      await play(40)
      await same(copies)
      // one joins from the log, one from a snapshot, and both go on with the others
      copies.push(await join(hub, 'C', src, lag))
      await same(copies)
      const server = await DocumentClient.open(src, { worker: false })
      const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('x')!.log })))
      const held = await server.call('save')
      expect(hub.snapshot('x', snap)).toBe(true)
      copies.push(await join(hub, 'D', held, lag, snap.seq))
      server.destroy()
      await same(copies)
      await play(40)
      await same(copies)
      grew += hub.rooms.get('x')!.log.flatMap((b) => b.ops as { op?: { op: string; down?: unknown; right?: unknown } }[]).filter((o) => o.op?.op === 'table' && (o.op.down || o.op.right)).length
      for (const c of copies) {
        c.collab.close()
        c.client.destroy()
      }
    }
    expect(grew).toBeGreaterThan(0)
  }, 600_000)
})

describe('columns widened for what a table took in', () => {
  const widths = async (o: Opened) => (await saved(o)).sheet.match(/<cols>.*<\/cols>/)?.[0] ?? ''
  test('they go with the entry, not with the growth', async () => {
    const o = await open()
    const was = await widths(o)
    const res = (await o.engine.call('xlsx.set', [0, [{ r: 4, c: 1, input: '123456789012345' }], { grow: true }])) as XlsxEditResult
    await o.engine.call('xlsx.sheetOp', [0, { op: 'widen', cols: [{ c: 1, px: 200 }], joins: res.step }])
    const wide = await widths(o)
    expect(wide).not.toBe(was)
    await undo(o) // the growth
    expect(await widths(o)).toBe(wide)
    await undo(o) // the entry
    expect(await widths(o)).toBe(was)
  })
  test('the row Tab adds does not take the widening either', async () => {
    const o = await open()
    const was = await widths(o)
    const res = (await o.engine.call('xlsx.set', [0, [{ r: 3, c: 1, input: '123456789012345' }], { grow: true, addRow: 'List' }])) as XlsxEditResult
    await o.engine.call('xlsx.sheetOp', [0, { op: 'widen', cols: [{ c: 1, px: 200 }], joins: res.step }])
    const wide = await widths(o)
    expect(wide).not.toBe(was)
    await undo(o) // the row
    expect(await widths(o)).toBe(wide)
    await undo(o) // the entry
    expect(await widths(o)).toBe(was)
  })
})

describe('a growth is a change like any other to what is computed', () => {
  /** the table of `ITEMS`, with formulas that read it in ways that name no cell of it, here and on a sheet not read yet */
  const readers = () =>
    book({
      names: '<definedName name="Through">INDIRECT("List[Qty]")</definedName><definedName name="Outer">Inner*1</definedName><definedName name="Inner">SUM(List[Qty])</definedName>',
      sheets: [
        {
          name: 'Data',
          rows: rows([
            ['Item', 'Qty', null, { f: 'SUM(INDIRECT("List[Qty]"))' }, { f: 'ROWS(INDIRECT("List"))' }, { f: 'SUM(Through)' }, { f: 'Outer' }, { f: 'COLUMNS(INDIRECT("List"))' }],
            ['Pen', 2, null, { f: 'SUM(OFFSET(B1,1,0,ROWS(List),1))' }],
            ['Ink', 3],
            ['Pad', 4],
            [null, null, null, null, null, null, null, { f: 'List[[#This Row],[Qty]]*2' }],
          ]),
          tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
        },
        { name: 'Other', rows: rows([[{ f: 'SUM(List[Qty])' }, { f: 'ROWS(INDIRECT("List"))' }, { f: 'SUM(Through)' }, { f: 'Outer' }, { f: 'COUNTA(List[#Headers])' }]]) },
      ],
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:B4"><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>`,
      },
    })
  /** what every formula shows, and what it shows once all of them are computed anew */
  async function both(o: Opened) {
    const read = async () => {
      const out: string[] = []
      for (const sheet of [0, 1]) {
        await o.load(sheet)
        const b: any = await o.engine.call('xlsx.block', [sheet, 0, 40])
        for (const row of b.rows) for (const [c, shown] of row.cells) out.push(`${sheet}:${row.r},${c}=${shown}`)
      }
      return out
    }
    const shown = await read()
    ;(o.engine as any).xlsxEd.recalcAll()
    return [shown, await read()]
  }

  test('through INDIRECT, a name, [@…] beside the table, from another sheet; and Undo and Redo of it', async () => {
    const o = await openBook(await readers())
    await type(o, ['B5', '10'])
    expect(await shown(o, 'D1', 'E1', 'F1', 'G1', 'H5')).toEqual(['19', '4', '19', '19', '20'])
    let [now, full] = await both(o)
    expect(now).toEqual(full)
    await undo(o)
    ;[now, full] = await both(o)
    expect(now).toEqual(full)
    expect(await shown(o, 'D1', 'E1', 'G1')).toEqual(['9', '3', '9'])
    await redo(o)
    ;[now, full] = await both(o)
    expect(now).toEqual(full)
    expect(await shown(o, 'D1', 'E1', 'H5')).toEqual(['19', '4', '20'])
  })

  test('random growths, edits, undo and redo show what computing everything anew shows', async () => {
    for (let seed = 1; seed <= Number(process.env.GROW_SEEDS ?? 25); seed++) {
      const rnd = lcg(seed)
      const pick = (n: number) => Math.floor(rnd() * n)
      const o = await openBook(await readers())
      const log: string[] = []
      for (let i = 0; i < 14; i++) {
        const x = pick(10)
        const ref = `${'ABC'[pick(3)]}${2 + pick(8)}`
        if (x < 5) {
          const input = ref[0] === 'A' && rnd() < 0.5 ? 'x' : rnd() < 0.15 ? '=1+2' : String(pick(9) + 1)
          log.push(`${ref}=${input}`)
          await type(o, [ref, input])
        } else if (x === 5) {
          log.push(`clear ${ref}`)
          await type(o, [ref, ''])
        } else if (x === 6) {
          log.push('tab')
          await o.engine.call('xlsx.addRow', [0, 'List'])
        } else if (x < 9) {
          log.push('undo')
          await undo(o)
        } else {
          log.push('redo')
          await redo(o)
        }
        const [now, full] = await both(o)
        expect({ seed, log, now }).toEqual({ seed, log, now: full })
      }
    }
  }, 600_000)
})
