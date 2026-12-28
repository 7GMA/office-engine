/** Rows and columns inserted take the format of the row above / the column to their left (#359) */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, unzip, type SheetSpec } from './xlsx-builder'

/** A, B … Z, AA … */
const colName = (i: number): string => (i < 26 ? '' : colName(Math.floor(i / 26) - 1)) + String.fromCharCode(65 + (i % 26))
const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
/** 1: 1,234.50, 2: bold, 3: 10%, 4: a cell typed in on a protected sheet */
const STYLES =
  `<styleSheet xmlns="${X}"><fonts count="2"><font/><font><b/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>` +
  '<cellXfs count="5"><xf/><xf numFmtId="4" applyNumberFormat="1"/><xf fontId="1" applyFont="1"/><xf numFmtId="9" applyNumberFormat="1"/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>'
const c = (ref: string, v: number | '' = '', s?: number) => `<c r="${ref}"${s === undefined ? '' : ` s="${s}"`}${v === '' ? '/>' : `><v>${v}</v></c>`}`
const file = (sheet: Partial<SheetSpec>, more: Record<string, unknown> = {}) => book({ sheets: [{ name: 'S', ...sheet }], styles: STYLES, ...more })
/** the cells written with a format, `A1:2`; a row or column with one or a size of its own as in the file */
const written = async (blob: Blob) => {
  const xml = await (await unzip(blob)).text('xl/worksheets/sheet1.xml')
  const cells = [...xml.matchAll(/<c r="([A-Z]+\d+)"(?: s="(\d+)")?/g)].map((m) => `${m[1]}:${m[2] ?? 0}`).join(' ')
  const rows = [...xml.matchAll(/<row r="(\d+)"([^>]+?)\/?>/g)].map((m) => m[1] + m[2]).join('; ')
  return { cells, rows, cols: /<cols>(.*)<\/cols>/.exec(xml)?.[1] ?? '', xml }
}
const start = async (sheet: Partial<SheetSpec>, more?: Record<string, unknown>) => {
  const o = await openBook(await file(sheet, more))
  const op = (x: SheetOp) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
  return { ...o, op, undo: () => o.engine.call('xlsx.undo', []), redo: () => o.engine.call('xlsx.redo', []), written: async () => written((await o.save()).blob) }
}

describe('inserted rows and columns take the format of their neighbour (#359)', () => {
  test('a row: the formats and the height of the row above, one Undo', async () => {
    const o = await start({ rows: `<row r="1">${c('A1', 1)}</row><row r="2" ht="40" customHeight="1">${c('A2', 1234.5, 1)}${c('B2', '', 2)}${c('C2', 7)}</row><row r="3">${c('A3', 1300, 1)}</row>` })
    const before = await o.written()
    await o.op({ op: 'insertRows', at: 2, n: 2 })
    await o.set(0, 'A3', '99')
    expect(await o.shown(0, 2, 0)).toBe('99.00')
    const now = await o.written()
    expect(now.cells).toBe('A1:0 A2:1 B2:2 C2:0 A3:1 B3:2 A4:1 B4:2 A5:1')
    expect(now.rows).toBe('2 ht="40" customHeight="1"; 3 ht="40" customHeight="1"; 4 ht="40" customHeight="1"')
    // the rows inserted are each their own: what is typed in one is not in the other
    expect(await o.shown(0, 3, 0)).toBe('')
    // saved and read again
    const again = await openBook((await o.save()).blob)
    await again.set(0, 'A4', '1300')
    expect(await again.shown(0, 3, 0)).toBe('1,300.00')
    await o.undo()
    await o.undo()
    expect(await o.written()).toEqual(before)
    await o.redo()
    expect((await o.written()).cells).toBe('A1:0 A2:1 B2:2 C2:0 A3:1 B3:2 A4:1 B4:2 A5:1')
  })

  test('nothing above the first row, a hidden or measured height is not taken, a whole-row format is', async () => {
    const o = await start({
      rows: `<row r="1" ht="60">${c('A1', 1, 2)}</row><row r="2" ht="30" customHeight="1" hidden="1">${c('A2', 2, 1)}</row><row r="4" s="2" customFormat="1" outlineLevel="1">${c('A4', 4, 2)}${c('B4', 4)}${c('C4', 4, 1)}</row>`,
    })
    await o.op({ op: 'insertRows', at: 4, n: 1 })
    await o.op({ op: 'insertRows', at: 2, n: 1 })
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    await o.op({ op: 'insertRows', at: 0, n: 1 })
    const now = await o.written()
    // 1: bare; 3: from the first; 5: from the hidden one; 8: of the whole row, a cell only where it is another format
    expect(now.cells).toBe('A2:2 A3:2 A4:1 A5:1 A7:2 B7:0 C7:1 B8:0 C8:1')
    expect(now.rows).toBe('2 ht="60"; 4 ht="30" customHeight="1" hidden="1"; 5 ht="30" customHeight="1"; 7 s="2" customFormat="1" outlineLevel="1"; 8 s="2" customFormat="1"')
  })

  test('a column: the formats and the width of the column to its left; whole columns cost no cells', async () => {
    const o = await start({ head: '<cols><col min="2" max="2" width="20" customWidth="1" style="3"/></cols>', rows: `<row r="1">${c('A1', 1, 2)}${c('B1', 2, 3)}${c('C1', 3)}</row><row r="2">${c('B2', 5, 1)}</row><row r="3" s="2" customFormat="1">${c('B3', 5, 2)}</row><row r="4">${c('B4', 5)}</row>` })
    const before = await o.written()
    await o.op({ op: 'insertCols', at: 2, n: 2 })
    const now = await o.written()
    expect(now.cells).toBe('A1:2 B1:3 E1:0 B2:1 C2:1 D2:1 B3:2 B4:0 C4:0 D4:0')
    expect(now.cols).toBe('<col min="2" max="4" width="20" customWidth="1" style="3"/>')
    await o.set(0, 'C1', '0.5')
    await o.set(0, 'D9', '0.5')
    expect([await o.shown(0, 0, 2), await o.shown(0, 8, 3)]).toEqual(['50%', '50%'])
    for (let i = 0; i < 3; i++) await o.undo()
    expect(await o.written()).toEqual(before)
    // the first column has none to its left
    await o.op({ op: 'insertCols', at: 0, n: 1 })
    expect((await o.written()).cells).toBe('B1:2 C1:3 D1:0 C2:1 C3:2 C4:0')
  })

  test('under the header row of a table the formats of its first row of data; beside it those of the row above', async () => {
    const table = `<table xmlns="${X}" id="1" name="T" displayName="T" ref="A1:C3"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns></table>`
    const head = (ref: string, t: string) => `<c r="${ref}" s="2" t="inlineStr"><is><t>${t}</t></is></c>`
    const o = await start(
      { rows: `<row r="1">${head('A1', 'a')}${head('B1', 'b')}${head('C1', 'c')}${c('D1', 1, 2)}</row><row r="2">${c('A2', 1, 1)}${c('B2', 2)}</row><row r="3">${c('A3', 1, 3)}</row>`, tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
      {
        parts: { 'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>' },
        types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      },
    )
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    expect((await o.written()).cells).toBe('A1:2 B1:2 C1:2 D1:2 A2:1 D2:2 A3:1 B3:0 A4:3')
    // a column in it: its header cell is named, in the format of the one to its left
    await o.op({ op: 'insertCols', at: 1, n: 1 })
    expect(await o.shown(0, 0, 1)).toMatch(/^Column\d$/)
    expect((await o.written()).cells).toBe('A1:2 B1:2 C1:2 D1:2 E1:2 A2:1 B2:1 E2:2 A3:1 B3:1 C3:0 A4:3 B4:3')
  })

  test('under a header row the height and the format of the first row of data, not those of the header', async () => {
    const table = `<table xmlns="${X}" id="1" name="T" displayName="T" ref="A1:A3"><autoFilter ref="A1:A3"/><tableColumns count="1"><tableColumn id="1" name="a"/></tableColumns></table>`
    const o = await start(
      {
        rows: `<row r="1" ht="60" customHeight="1" s="2" customFormat="1"><c r="A1" s="2" t="inlineStr"><is><t>a</t></is></c></row><row r="2" ht="30" customHeight="1" s="1" customFormat="1">${c('A2', 1, 1)}</row><row r="3">${c('A3', 1)}</row>`,
        tail: '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts>',
      },
      {
        parts: { 'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>' },
        types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      },
    )
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    expect((await o.written()).rows).toBe('1 ht="60" customHeight="1" s="2" customFormat="1"; 2 ht="30" customHeight="1" s="1" customFormat="1"; 3 ht="30" customHeight="1" s="1" customFormat="1"')
  })

  test('a cell without a format in a column or a row that has one: the new cell has none either, also read again', async () => {
    const o = await start({
      head: '<cols><col min="2" max="2" width="12" customWidth="1" style="3"/></cols>',
      rows: `<row r="1">${c('A1', 1)}${c('B1', 5)}</row><row r="4" s="3" customFormat="1">${c('A4', 5)}</row>`,
    })
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    await o.op({ op: 'insertCols', at: 1, n: 1 })
    expect((await o.written()).cells).toBe('A1:0 C1:0 C2:0 A5:0 B5:0')
    // (C2 is below what was B1, B5 right of A5)
    const typed = async (x: typeof o | Awaited<ReturnType<typeof openBook>>) => {
      await x.set(0, 'C2', '0.5')
      await x.set(0, 'B5', '0.5')
      await x.set(0, 'C3', '0.5')
      await x.set(0, 'C5', '0.5')
      return [await x.shown(0, 1, 2), await x.shown(0, 4, 1), await x.shown(0, 2, 2), await x.shown(0, 4, 2)]
    }
    const again = await openBook((await o.save()).blob)
    expect(await typed(o)).toEqual(['0.5', '0.5', '50%', '50%'])
    expect(await typed(again)).toEqual(['0.5', '0.5', '50%', '50%'])
    // one emptied, taken back and emptied again keeps it as well
    await o.undo()
    await o.undo()
    await o.undo()
    await o.undo()
    await o.redo()
    await o.undo()
    expect((await o.written()).cells).toBe('A1:0 C1:0 C2:0 A5:0 B5:0')
  })

  test('a cell of a row whose format was cleared, in a column that has one: sorted into another row it has none, also read again', async () => {
    const o = await start({
      head: '<cols><col min="2" max="2" width="12" customWidth="1" style="3"/></cols>',
      rows: `<row r="1">${c('A1', 2)}</row><row r="2">${c('A2', 1)}</row>`,
    })
    await o.engine.call('xlsx.format', [0, { r0: 0, c0: 0, r1: 0, c1: 16383 }, { clear: true }])
    const again = await openBook((await o.save()).blob)
    const sorted = async (x: typeof o | typeof again) => {
      await x.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 1, c1: 1 }, col: 0 }])
      await x.set(0, 'B1', '0.5')
      await x.set(0, 'B2', '0.5')
      return [await x.shown(0, 0, 1), await x.shown(0, 1, 1)]
    }
    // (B1: the row is the plain one still, B2: the cell that was in it)
    expect(await sorted(o)).toEqual(['0.5', '0.5'])
    expect(await sorted(again)).toEqual(['0.5', '0.5'])
  })

  test('a merged cell it goes through, a row deleted and inserted again', async () => {
    const o = await start({ rows: `<row r="1">${c('A1', 1, 2)}${c('B1', 2, 1)}</row><row r="2">${c('A2', '', 2)}${c('B2', 3, 1)}</row><row r="3">${c('B3', 4, 3)}</row>`, tail: '<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>' })
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    let now = await o.written()
    expect(now.xml).toContain('<mergeCell ref="A1:A3"/>')
    expect(now.cells).toBe('A1:2 B1:1 A2:2 B2:1 A3:2 B3:1 B4:3')
    await o.op({ op: 'deleteRows', at: 3, n: 1 })
    await o.undo()
    expect((await o.written()).cells).toBe(now.cells)
    await o.op({ op: 'deleteRows', at: 3, n: 1 })
    await o.op({ op: 'insertRows', at: 3, n: 1 })
    now = await o.written()
    expect(now.cells).toBe('A1:2 B1:1 A2:2 B2:1 A3:2 B3:1 A4:2 B4:1')
  })

  test('a protected sheet that lets rows in: what is typed in above can be typed in the new row', async () => {
    const o = await start({ rows: `<row r="1">${c('A1', 1, 4)}</row>`, tail: '<sheetProtection sheet="1" insertRows="0"/>' })
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    await o.set(0, 'A2', '5')
    expect(await o.shown(0, 1, 0)).toBe('5')
    await expect(o.set(0, 'B2', '5')).rejects.toThrow('protected')
  })

  test('5,000 rows and 200 columns in a large sheet: the rows share what they hold, the columns past a limit are bare', async () => {
    let xml = ''
    for (let r = 1; r <= 5000; r++) xml += `<row r="${r}">${c('A' + r, r, 1)}${c('B' + r, r, 2)}</row>`
    const o = await start({ rows: xml })
    await o.op({ op: 'insertRows', at: 100, n: 5000 })
    await o.set(0, 'A5100', '3')
    expect(await o.shown(0, 5099, 0)).toBe('3.00')
    expect(await o.shown(0, 5098, 0)).toBe('')
    await o.undo()
    await o.undo()
    await o.op({ op: 'insertCols', at: 2, n: 200 })
    await o.set(0, 'C5', '3')
    const { cells } = await o.written()
    expect(cells).toContain('C5:2')
    expect(cells.split(' ').length).toBeLessThanOrEqual(10_000 + 500_000)
  }, 60_000)
})

test('rows past the limit of cells are bare, and have the height and the format of whole rows', async () => {
  // (600 cells a row: the limit is reached after 833 rows)
  const wide = Array.from({ length: 600 }, (_, i) => c(colName(i) + '1', '', 2)).join('')
  const o = await start({ rows: `<row r="1" ht="40" customHeight="1" s="1" customFormat="1">${wide}</row>` })
  await o.op({ op: 'insertRows', at: 1, n: 1000 })
  const { rows, cells } = await o.written()
  expect(cells).toContain(' A834:2 ')
  expect(cells).not.toContain('A835:')
  expect(rows).toContain('; 1001 ht="40" customHeight="1" s="1" customFormat="1"')
}, 60_000)

describe('in a room', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  const join = async (hub: CollabHub, blob: Blob, name: string, latency: () => number, base = 0) => {
    const client = await DocumentClient.open(blob, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(20)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'r', user: { name }, base })
    return { client, collab, op: (x: SheetOp) => client.call('xlsx.sheetOp', 0, x) }
  }

  test('an empty cell without a format in a formatted column: one who joins from the saved file later types into the same', async () => {
    const hub = new CollabHub()
    const blob = await file({ head: '<cols><col min="2" max="2" width="12" customWidth="1" style="3"/></cols>', rows: `<row r="1">${c('A1', 1)}${c('B1', 5)}</row>` })
    const a = await join(hub, blob, 'Ann', () => 1)
    const rest = async (cs: (typeof a)[]) => {
      for (let i = 0; i < 200; i++) {
        await sleep(5)
        await Promise.all(cs.map((x) => x.collab.session.idle()))
        if (cs.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && new Set(cs.map((x) => x.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await rest([a])
    await a.op({ op: 'insertRows', at: 1, n: 1 })
    await a.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '7' }])
    await a.client.call('xlsx.undo')
    await rest([a])
    // a server's snapshot of the room, and a reader of it
    const server = await DocumentClient.open(blob, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const saved = await server.call('save')
    expect(hub.snapshot('r', snap)).toBe(true)
    const late = await join(hub, saved, 'Joe', () => 1, snap.seq)
    await rest([a, late])
    await late.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '0.5' }])
    await rest([a, late])
    const shown = async (x: typeof a) => (await x.client.call('xlsx.block', 0, 1, 2)).rows[0].cells.map((q) => [q[0], q[1]])
    expect(await shown(late)).toEqual([[1, '0.5']])
    expect(await shown(a)).toEqual([[1, '0.5']])
    expect(await late.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    a.collab.close()
    late.collab.close()
  })

  test('a format set by one while the other inserts below it: the copies end equal; undo and redo of the insert', async () => {
    const blob = await file({ rows: `<row r="1">${c('A1', 1, 1)}</row><row r="2">${c('A2', 2, 1)}${c('B2', 5)}</row><row r="3">${c('A3', 3, 1)}</row>` })
    for (const [la, lb] of [[1, 12], [12, 1], [5, 5]]) {
      const hub = new CollabHub()
      const a = await join(hub, blob, 'Ann', () => la)
      const b = await join(hub, blob, 'Bo', () => lb)
      const settle = async () => {
        for (let i = 0; i < 200; i++) {
          await sleep(5)
          await Promise.all([a, b].map((x) => x.collab.session.idle()))
          if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
        }
        throw new Error('did not settle')
      }
      const same = async () => {
        await settle()
        const [x, y] = [await written(await a.client.call('save')), await written(await b.client.call('save'))]
        expect(x.xml).toBe(y.xml)
        return x.cells
      }
      await settle()
      await Promise.all([a.client.call('xlsx.format', 0, { r0: 1, c0: 0, r1: 1, c1: 1 }, { b: true }), b.op({ op: 'insertRows', at: 2, n: 1 }), a.op({ op: 'rowHeight', r0: 1, r1: 1, px: 50 })])
      const cells = await same()
      expect(cells).toMatch(/A3:[1-9]/)
      await b.client.call('xlsx.undo')
      expect(await same()).not.toContain('A4')
      await b.client.call('xlsx.redo')
      expect(await same()).toContain('A4:1')
      await Promise.all([a.op({ op: 'insertCols', at: 1, n: 1 }), b.op({ op: 'insertCols', at: 1, n: 2 }), a.client.call('xlsx.set', 0, [{ r: 2, c: 0, input: '9' }])])
      await same()
      a.collab.close()
      b.collab.close()
    }
  }, 60_000)
})
