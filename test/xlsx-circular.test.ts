import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { at, book, openBook, rows, unzip, type Opened } from './xlsx-builder'

const SHEET = 'xl/worksheets/sheet1.xml'
const cellXml = (xml: string, ref: string) => new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(xml)?.[0] ?? ''
const ITERATE = '<calcPr calcId="191029" iterate="1" iterateCount="100" iterateDelta="0.001"/>'

/** "interest on the balance including the interest": B1 = 1000, B2 = B3*0.1, B3 = B1+B2, and B4 after the circle */
const interest = (calcPr?: string) =>
  book({
    ...(calcPr ? { calcPr } : {}),
    sheets: [{ name: 'S', rows: rows([[null, 1000], [null, { f: 'B3*0.1', v: 111.111 }], [null, { f: 'B1+B2', v: 1111.111 }], [null, { f: 'B3*2', v: 2222.222 }]]) }],
  })

const shown = async (o: Opened, refs: string[], sheet = 0) => Promise.all(refs.map((x) => o.shown(sheet, at(x).r, at(x).c)))
const numbers = async (o: Opened, refs: string[]) => (await shown(o, refs)).map((v) => Math.round(Number(v) * 100) / 100)
const circular = async (o: Opened, ref: string, input: string) => ((await o.set(0, ref, input)) as any).circular

async function settle(cs: Collab[]) {
  for (let i = 0; i < 400; i++) {
    await new Promise((r) => setTimeout(r, 5))
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function room(src: Blob, names = ['a', 'b']) {
  const hub = new CollabHub()
  const copies: { client: DocumentClient; collab: Collab }[] = []
  const join = async (name: string) => {
    const client = await DocumentClient.open(src, { worker: false })
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 5))
    copies.push({ client, collab })
    return client
  }
  for (const n of names) await join(n)
  return {
    hub,
    copies,
    join,
    settle: () => settle(copies.map((c) => c.collab)),
    /** the values the file of each copy holds in `refs` of the first sheet */
    saved: async (refs: string[]) => {
      const out: string[][] = []
      for (const c of copies) {
        await c.client.call('xlsx.load', 0)
        const xml = await (await unzip(await c.client.call('save'))).text(SHEET)
        out.push(refs.map((r) => /<v>([^<]*)<\/v>/.exec(cellXml(xml, r))?.[1] ?? ''))
      }
      return out
    },
    close: () => copies.forEach((c) => c.client.destroy()),
  }
}

describe('#416 iterative calculation', () => {
  test('a circle is iterated from what the file holds, what reads it computes after it, and the settings are saved', async () => {
    const o = await openBook(await interest(ITERATE))
    expect(await shown(o, ['B2', 'B3'])).toEqual(['111.111', '1111.111'])
    const res: any = await o.set(0, 'B1', '2000')
    expect(res.circular).toBeUndefined()
    expect(await numbers(o, ['B2', 'B3', 'B4'])).toEqual([222.22, 2222.22, 4444.44])
    const z = await o.save()
    const xml = await z.text(SHEET)
    expect(cellXml(xml, 'B2')).toMatch(/<f>B3\*0\.1<\/f><v>222\.22/)
    expect(xml).not.toContain('#REF!')
    expect(await z.text('xl/workbook.xml')).toContain('iterate="1" iterateCount="100" iterateDelta="0.001"')
    // read again, the values are those saved
    const re = await openBook(z.blob)
    expect(await numbers(re, ['B2', 'B3', 'B4'])).toEqual([222.22, 2222.22, 4444.44])
  })

  test('Undo and Redo compute it again, from what the cells hold', async () => {
    const o = await openBook(await interest(ITERATE))
    await o.set(0, 'B1', '2000')
    await o.engine.call('xlsx.undo', [])
    expect(await numbers(o, ['B1', 'B2', 'B3', 'B4'])).toEqual([1000, 111.11, 1111.11, 2222.22])
    await o.engine.call('xlsx.redo', [])
    expect(await numbers(o, ['B2', 'B3', 'B4'])).toEqual([222.22, 2222.22, 4444.44])
  })

  test('iterateCount bounds the rounds; a counter counts them', async () => {
    const o = await openBook(await book({ calcPr: '<calcPr iterate="1" iterateCount="7"/>', sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B1', '=B1+A1')
    expect(await shown(o, ['B1'])).toEqual(['7'])
    // from what it holds, as Excel goes on
    await o.set(0, 'A1', '2')
    expect(await shown(o, ['B1'])).toEqual(['21'])
    // an accumulator moves on at Undo too: that is a computation like any other
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['B1'])).toEqual(['28'])
  })

  test('a file without cached values is iterated when it is read', async () => {
    const o = await openBook(await book({ calcPr: '<calcPr iterate="true"/>', sheets: [{ name: 'S', rows: rows([[1000, { f: 'C1*0.1' }, { f: 'A1+B1' }]]) }] }))
    for (let i = 0; i < 100 && (await o.shown(0, 0, 2)) === ''; i++) await new Promise((r) => setTimeout(r, 5))
    expect(await numbers(o, ['B1', 'C1'])).toEqual([111.11, 1111.11])
  })

  test('32,767 rounds of 2,000 cells are cut short', async () => {
    // a ring that never settles
    const n = 2000
    const grid = rows(Array.from({ length: n }, (_, i) => [{ f: i ? `A${i}+1` : `A${n}+1`, v: 0 }, 1]))
    const o = await openBook(await book({ calcPr: '<calcPr iterate="1" iterateCount="32767"/>', sheets: [{ name: 'S', rows: grid }] }))
    await o.set(0, 'A1', `=A${n}+B1`)
    // each round adds `n`
    const rounds = Number(await o.shown(0, n - 1, 0)) / n
    expect(rounds).toBeGreaterThan(300)
    expect(rounds).toBeLessThan(1000)
  }, 120_000)

  test('in a room every copy reaches the same values, one that joins later too', async () => {
    const r = await room(await interest(ITERATE))
    const [a, b] = r.copies.map((c) => c.client)
    // at once: each computes its own edit before it hears of the other's
    await Promise.all([a.call('xlsx.set', 0, [{ ...at('B1'), input: '2000' }]), b.call('xlsx.set', 0, [{ ...at('C1'), input: '=B3+1' }])])
    await r.settle()
    await a.call('xlsx.set', 0, [{ ...at('B1'), input: '3000' }])
    await b.call('xlsx.set', 0, [{ ...at('B1'), input: '4000' }])
    await r.settle()
    await a.call('xlsx.undo')
    await r.settle()
    await r.join('c')
    await r.settle()
    const [first, ...others] = await r.saved(['B2', 'B3', 'B4', 'C1'])
    expect(Number(first[0])).toBeGreaterThan(300)
    for (const other of others) expect(other).toEqual(first)
    r.close()
  }, 60_000)

  test('in a room a counter is computed from zero, whatever each copy did before', async () => {
    const r = await room(await book({ calcPr: '<calcPr iterate="1" iterateCount="7"/>', sheets: [{ name: 'S', rows: rows([[1, { f: 'B1+A1', v: 100 }]]) }] }))
    const [a, b] = r.copies.map((c) => c.client)
    await Promise.all([a.call('xlsx.set', 0, [{ ...at('A1'), input: '2' }]), b.call('xlsx.set', 0, [{ ...at('D1'), input: '5' }])])
    await r.settle()
    expect(await r.saved(['B1'])).toEqual([['14'], ['14']])
    r.close()
  }, 60_000)

  test('in a room a circle with the time in it keeps what it holds and says so; one typed there shows 0', async () => {
    const r = await room(await book({ calcPr: ITERATE, sheets: [{ name: 'S', rows: rows([[1, { f: 'IF(A1="",NOW(),B1)', v: 45000 }]]) }] }))
    const [a, b] = r.copies.map((c) => c.client)
    const res: any = await a.call('xlsx.set', 0, [{ ...at('A1'), input: '2' }])
    expect(res.uncomputed).toEqual([{ sheet: 0, r: 0, c: 1 }])
    expect(res.circular).toBeUndefined()
    // nothing it reads changed: nothing to say
    expect(((await b.call('xlsx.set', 0, [{ ...at('E1'), input: '2' }])) as any).uncomputed).toBeUndefined()
    await r.settle()
    expect(await r.saved(['B1'])).toEqual([['45000'], ['45000']])
    await b.call('xlsx.set', 0, [{ ...at('D1'), input: '=IF(A1="","",IF(D1="",NOW(),D1))' }])
    await r.settle()
    await r.join('c')
    await r.settle()
    expect(await r.saved(['B1', 'D1'])).toEqual([['45000', '0'], ['45000', '0'], ['45000', '0']])
    r.close()
  }, 60_000)

  test('a circle takes in what a later round reads, and computes what reads it after it', async () => {
    const o = await openBook(await book({ calcPr: ITERATE, sheets: [{ name: 'S', rows: rows([[0]]) }] }))
    await o.set(0, 'B1', '=IF(C1>5,D1,1)')
    await o.set(0, 'C1', '=B1+10*A1')
    await o.set(0, 'D1', '=B1*0.5+100')
    await o.set(0, 'E1', '=B1*2')
    await o.set(0, 'A1', '1')
    expect(await numbers(o, ['B1', 'C1', 'D1', 'E1'])).toEqual([200, 210, 200, 400])
  })

  test('Undo where the members of a circle change', async () => {
    const o = await openBook(await book({ calcPr: ITERATE, sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B1', '=C1*0.5+IF(A1>0,D1*0.3,0)+2')
    await o.set(0, 'C1', '=B1*0.5')
    await o.set(0, 'D1', '=IF(A1>0,B1*0.5,5)')
    const inside = await numbers(o, ['B1', 'C1', 'D1'])
    expect(inside).toEqual([3.33, 1.67, 1.67])
    await o.set(0, 'A1', '0')
    expect(await numbers(o, ['B1', 'C1', 'D1'])).toEqual([2.67, 1.33, 5])
    await o.engine.call('xlsx.undo', [])
    expect(await numbers(o, ['B1', 'C1', 'D1'])).toEqual(inside)
  })

})

describe('#416 a circular reference without iterative calculation', () => {
  test('a circle of the file keeps its values until a change reaches it, then shows 0 and says so', async () => {
    const o = await openBook(await interest())
    expect(await circular(o, 'D1', '7')).toBeUndefined()
    expect(await shown(o, ['B2', 'B3', 'B4'])).toEqual(['111.111', '1111.111', '2222.222'])
    expect(await circular(o, 'B1', '2000')).toEqual([{ sheet: 0, r: 1, c: 1 }, { sheet: 0, r: 2, c: 1 }])
    expect(await shown(o, ['B2', 'B3', 'B4'])).toEqual(['0', '0', '0'])
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'B3')).toContain('<v>0</v>')
  })

  test('one with the time in it that a change elsewhere does not reach keeps its values', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, { f: 'IF(A1="",NOW(),B1)', v: 45000 }]]) }] }))
    expect(await circular(o, 'D1', '7')).toBeUndefined()
    expect(await shown(o, ['B1'])).toEqual(['45000'])
    expect(await circular(o, 'A1', '2')).toBeDefined()
    expect(await shown(o, ['B1'])).toEqual(['0'])
  })

  test('each action that computes one to 0 says so once, with its cells', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5]]) }] }))
    const loop = [{ sheet: 0, r: 0, c: 1 }, { sheet: 0, r: 0, c: 2 }]
    expect(await circular(o, 'B1', '=C1+A1')).toBeUndefined()
    expect(await circular(o, 'D1', '=C1+1')).toBeUndefined()
    expect(await circular(o, 'C1', '=B1')).toEqual(loop)
    expect(await shown(o, ['B1', 'C1', 'D1'])).toEqual(['0', '0', '1'])
    // computed again, and 0 already: nothing to say
    expect(await circular(o, 'A1', '6')).toBeUndefined()
    expect(await circular(o, 'F1', '6')).toBeUndefined()
    expect(((await o.engine.call('xlsx.undo', [])) as any).circular).toBeUndefined()
    expect(((await o.engine.call('xlsx.undo', [])) as any).circular).toBeUndefined()
    // the formula that closes it taken back, and made again: entered anew
    expect(((await o.engine.call('xlsx.undo', [])) as any).circular).toBeUndefined()
    expect(((await o.engine.call('xlsx.redo', [])) as any).circular).toEqual(loop)
    // (made by an INDIRECT's text, or by rows put into a range)
    await o.set(0, 'E3', '=INDIRECT(F3)+1')
    expect(await circular(o, 'F3', 'E3')).toEqual([{ sheet: 0, r: 2, c: 4 }])
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'B1')).toContain('<f>C1+A1</f><v>0</v>')
    // broken: the cells compute again
    expect(await circular(o, 'C1', '=A1')).toBeUndefined()
    expect(await shown(o, ['B1', 'C1'])).toEqual(['10', '5'])
  })

  test('running totals that include themselves are found by the bounds of their ranges', async () => {
    const n = 3000
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: '' }] }))
    const res: any = await o.engine.call('xlsx.set', [0, Array.from({ length: n }, (_, i) => ({ r: i, c: 0, input: `=SUM(A1:A${i + 1})` }))])
    expect(res.circular.length).toBeGreaterThan(0)
    expect(await shown(o, ['A1', `A${n}`])).toEqual(['0', '0'])
    // two that read each other through such ranges are one circle
    await o.set(0, 'B1', '=SUM(B1:B3)')
    await o.set(0, 'B2', '=C1+1')
    await o.set(0, 'C1', '=B1')
    await o.set(0, 'D1', '=B2+1')
    expect(await shown(o, ['B1', 'B2', 'C1', 'D1'])).toEqual(['0', '0', '0', '1'])
  }, 30_000)

  test('through a range, a name, a 3-D reference, INDIRECT, OFFSET, a spill and across the stack', async () => {
    const o = await openBook(await book({ names: '<definedName name="Loop">S!$C$2</definedName>', sheets: [{ name: 'S', rows: rows([[1]]) }, { name: 'T', rows: rows([[2]]) }] }))
    const zero = async (ref: string, input: string) => {
      expect(await circular(o, ref, input)).toBeDefined()
      expect(await shown(o, [ref])).toEqual(['0'])
    }
    await zero('B1', '=SUM(A1:B1)')
    await zero('C2', '=Loop+1')
    await zero('D1', '=SUM(S:T!D1)')
    await zero('E1', '=INDIRECT("E1")+1')
    await zero('F1', '=SUM(OFFSET(A1,0,0,1,6))')
    // (a spill that reads what it fills goes round and stops)
    await o.set(0, 'A3', '=SEQUENCE(2,1,A4)')
    await o.set(0, 'G1', '=IF(A1>0,1,G1)')
    expect(await shown(o, ['G1'])).toEqual(['1'])
    const n = 3000
    await o.engine.call('xlsx.set', [0, Array.from({ length: n }, (_, i) => ({ r: i + 9, c: 0, input: i ? `=A${i + 9}+1` : `=A${n + 9}+1` }))])
    expect(await shown(o, ['A10', `A${n + 9}`])).toEqual(['0', '0'])
  })

  test('circles through one another, deeper than the stack: what is in one shows 0, what is not computes', async () => {
    const n = 600
    // each row reads the next; every fifth of the first half reads 49 rows back too: one circle up to row 296
    const input = (i: number) => (i === n - 1 ? '=1' : i < n / 2 && i % 5 === 0 && i >= 50 ? `=A${i + 2}+A${i - 48}` : `=A${i + 2}+1`)
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: '' }] }))
    await o.engine.call('xlsx.set', [0, Array.from({ length: n }, (_, i) => ({ r: i, c: 0, input: input(i) }))])
    expect(await shown(o, ['A1', 'A2', 'A296', 'A297', `A${n}`])).toEqual(['1', '0', '0', '304', '1'])
  }, 30_000)

  test('a conditional format on a circle is judged', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[{ f: 'B1', v: 1 }, { f: 'A1', v: 1 }]]), tail: '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1=B1</formula></cfRule></conditionalFormatting>' }] }))
    expect(await shown(o, ['A1'])).toEqual(['1'])
  })

  test('in a room copies that edit at once hold the same, and only who computed it is told', async () => {
    // B1 is in a circle only once A1 and D1 are both typed, by two copies
    const r = await room(await book({ sheets: [{ name: 'S', rows: rows([[0, { f: 'IF(A1>0,C1,D1)', v: 0 }, { f: 'B1+1', v: 1 }, 0]]) }] }))
    const [a, b] = r.copies.map((c) => c.client)
    await Promise.all([a.call('xlsx.set', 0, [{ ...at('A1'), input: '1' }]), b.call('xlsx.set', 0, [{ ...at('D1'), input: '5' }])])
    await r.settle()
    expect(await r.saved(['B1', 'C1'])).toEqual([['0', '0'], ['0', '0']])
    await a.call('xlsx.undo')
    await r.settle()
    expect(await r.saved(['B1', 'C1'])).toEqual([['5', '6'], ['5', '6']])
    r.close()
  }, 60_000)

  test('in a room with a CSE array in the circle the copies agree', async () => {
    const cell = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`
    const grid = `<row r="1">${cell('A1', 0)}<c r="B1"><f>IF(A1&gt;0,C1,D1)</f><v>0</v></c><c r="C1"><f t="array" ref="C1:C2">B1+{1;2}</f><v>1</v></c>${cell('D1', 0)}</row><row r="2">${cell('C2', 2)}</row>`
    const r = await room(await book({ sheets: [{ name: 'S', rows: grid }] }))
    const [a, b] = r.copies.map((c) => c.client)
    await Promise.all([a.call('xlsx.set', 0, [{ ...at('A1'), input: '1' }]), b.call('xlsx.set', 0, [{ ...at('D1'), input: '5' }])])
    await r.settle()
    await r.join('c')
    await r.settle()
    expect(r.copies.map((c) => c.collab.status)).toEqual(['live', 'live', 'live'])
    const [first, ...others] = await r.saved(['B1', 'C1', 'C2'])
    for (const other of others) expect(other).toEqual(first)
    r.close()
  }, 60_000)

})

describe('#543 what reads sheets by their order', () => {
  const RUN = 'A:B!A1'
  const workbook = () =>
    book({
      names: `<definedName name="Run">A:B!$A$1</definedName>`,
      sheets: [
        { name: 'A', rows: rows([[1]]) },
        { name: 'M', rows: rows([[10]]) },
        { name: 'B', rows: rows([[100]]) },
        { name: 'Out', rows: rows([[{ f: `SUM(${RUN})`, v: 111 }, { f: 'SUM(Run)', v: 111 }, { f: 'A1*2', v: 222 }, { f: 'SHEET()', v: 4 }, { f: 'SHEET(M!A1)', v: 2 }, { f: 'SHEETS()', v: 4 }, { f: 'INDIRECT("A!A1")', v: 1 }]]) },
      ],
    })
  const all = ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'G1']

  test('moved, duplicated, added, renamed and deleted: computed at once, and as saved', async () => {
    const o = await openBook(await workbook(), 3)
    const op = async (x: object, out: number, want: string[]) => {
      await o.engine.call('xlsx.bookOp', [x] as never)
      await o.load(out)
      // (INDIRECT is computed at every change: it finds the sheet by the name it has)
      expect(await shown(o, all, out)).toEqual(want)
    }
    // M behind B
    await op({ op: 'move', from: 1, to: 2 }, 3, ['101', '101', '202', '4', '3', '4', '1'])
    await op({ op: 'move', from: 2, to: 1 }, 3, ['111', '111', '222', '4', '2', '4', '1'])
    await op({ op: 'duplicate', index: 0 }, 4, ['112', '112', '224', '5', '3', '5', '1'])
    await op({ op: 'delete', index: 1 }, 3, ['111', '111', '222', '4', '2', '4', '1'])
    await op({ op: 'add', name: 'N', after: 0 }, 4, ['111', '111', '222', '5', '3', '5', '1'])
    // an end sheet is renamed: the formula and the name follow, INDIRECT of the old name finds nothing
    await op({ op: 'rename', index: 0, name: 'Z' }, 4, ['111', '111', '222', '5', '3', '5', '#REF!'])
    const z = await o.save()
    const xml = await z.text('xl/worksheets/sheet4.xml')
    expect(cellXml(xml, 'A1')).toContain('<v>111</v>')
    expect(cellXml(xml, 'E1')).toContain('<v>3</v>')
  })

  test('in a room every copy computes it', async () => {
    const r = await room(await workbook())
    const [a] = r.copies.map((c) => c.client)
    await a.call('xlsx.bookOp', { op: 'move', from: 1, to: 2 })
    await r.settle()
    for (const c of r.copies) {
      await c.client.call('xlsx.load', 3)
      const block = await c.client.call('xlsx.block', 3, 0, 1)
      expect(block.rows[0].cells.map((x) => x[1]).slice(0, 2)).toEqual(['101', '101'])
    }
    r.close()
  }, 60_000)
})

/** every value of the first sheet, as shown */
async function all(o: Opened) {
  await o.load(0)
  const block: any = await o.engine.call('xlsx.block', [0, 0, 40] as never)
  const out: string[] = []
  block.rows.forEach((row: any) => {
    for (const x of row.cells) if (x[1] !== '') out.push(`${String.fromCharCode(65 + x[0])}${row.r + 1}=${x[1]}`)
  })
  return out.sort().join(' ')
}

/** rows of a sheet from cells by address: a number, `#N/A`, or a formula with the value the file holds (`[f, v]`, `[f, v, range]` of an array) */
function grid(cells: Record<string, number | '#N/A' | [string, number, string?]>) {
  const by = new Map<number, string[]>()
  const esc = (x: string) => x.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  for (const [ref, v] of Object.entries(cells).sort((a, b) => at(a[0]).r - at(b[0]).r || at(a[0]).c - at(b[0]).c)) {
    const row = at(ref).r
    const xml = typeof v === 'number' ? `<c r="${ref}"><v>${v}</v></c>` : v === '#N/A' ? `<c r="${ref}" t="e"><v>#N/A</v></c>` : `<c r="${ref}"><f${v[2] ? ` t="array" ref="${v[2]}"` : ''}>${esc(v[0])}</f><v>${v[1]}</v></c>`
    by.set(row, [...(by.get(row) ?? []), xml])
  }
  return [...by].map(([r, c]) => `<row r="${r + 1}">${c.join('')}</row>`).join('')
}
const sheet = (cells: Parameters<typeof grid>[0]) => book({ sheets: [{ name: 'S', rows: grid(cells) }] })

describe('#416 who is in a circle follows from the workbook alone', () => {
  test('an error in a range does not hide what comes after it, with an array in the book or not', async () => {
    const extra: Parameters<typeof grid>[0][] = [{}, { F1: ['{1;2}', 1, 'F1:F2'] }, { F1: ['INDIRECT("Z1")', 0] }]
    for (const more of extra) {
      const o = await openBook(await sheet({ A1: '#N/A', ...more }))
      await o.set(0, 'B3', '=INDIRECT("Z1")')
      expect(await circular(o, 'A4', '=SUM(A1:C4)')).toBeDefined()
      for (const [ref, input] of [['H1', '1'], ['B1', '1'], ['H1', '2']]) {
        await o.set(0, ref, input)
        expect(await shown(o, ['A4'])).toEqual(['0'])
      }
    }
  })

  test('an error in one argument does not hide what the next one reads', async () => {
    for (const f of ['=SUM(A1,B3)', '=MAX(A1:A2,B3:B4)', '=AND(A1,B3)', '=MMULT(A1:A2,B3:B4)', '=VLOOKUP(A1,B3:C4,2)', '=MATCH(A1,B3:B4,0)', '=TREND(A1:A2,B3:B4)']) {
      const o = await openBook(await sheet({ A1: '#N/A' }))
      expect(await circular(o, 'B3', f)).toBeDefined()
      expect(await shown(o, ['B3'])).toEqual(['0'])
    }
  })

  test('a range other formulas keep is asked for all the same', async () => {
    for (let n = 0; n < 4; n++) {
      const others = Object.fromEntries(['D1', 'E1', 'F1'].slice(0, n).map((r) => [r, ['SUM(G1:G20)', 1] as [string, number]]))
      const o = await openBook(await sheet({ B1: ['C1+SUM(INDIRECT("G1:G20"))', 50], C1: ['B1', 50], ...others, G1: ['K1', 1], K1: 1 }))
      expect(await circular(o, 'K1', '7')).toBeDefined()
      expect(await shown(o, ['B1', 'C1'])).toEqual(['0', '0'])
    }
  })

  test('two edits give the same in either order: self-circles with an array formula', async () => {
    const cells: Parameters<typeof grid>[0] = { A1: ['SUM(A1:C4)*0.01', 64], B1: ['SUM(B1:A4)*0.05+1', 64], E1: ['B1+{1;2;3}', 1, 'E1:E3'], A2: ['A3+NA()', 63], B2: ['SUM(E1:E3)*0.1', 63], A3: 4 }
    const type = async (o: Opened) => void (await o.set(0, 'B4', '=SUM(A1:C4)*0.01'))
    const clear = async (o: Opened) => void (await o.engine.call('xlsx.sheetOp', [0, { op: 'clear', range: { r0: 2, c0: 0, r1: 3, c1: 0 } }] as never))
    const run = async (ops: ((o: Opened) => Promise<void>)[]) => {
      const o = await openBook(await sheet(cells))
      for (const op of ops) await op(o)
      return all(o)
    }
    expect(await run([type, clear])).toBe(await run([clear, type]))
  })

  /**
   * Random sheets: circles of the file, errors, array formulas, volatile functions. Two edits of values made in either
   * order, or with something unrelated elsewhere (an array, an INDIRECT, a cell without an error), give the same.
   */
  test('random sheets: the order of two edits and unrelated cells elsewhere change nothing', async () => {
    let seed = 11
    const pick = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const names = Array.from({ length: 12 }, (_, i) => `${'ABC'[i % 3]}${1 + Math.floor(i / 3)}`)
    const ref = () => names[pick(12)]
    const formula = () =>
      [
        () => `${ref()}+1`,
        () => `SUM(${ref()}:${ref()})*0.1+1`,
        () => `SUM(${ref()}:${ref()})`,
        () => `IF(${ref()}>6,${ref()},${ref()})`,
        () => `IF(ISERROR(SUM(${ref()}:${ref()})),1,${ref()})`,
        () => `INDIRECT("${ref()}")+1`,
        () => `SUM(INDIRECT("${ref()}:${ref()}"))`,
        () => `SUM(E1:E3)`,
        () => `${ref()}+NA()`,
      ][pick(9)]()
    for (let k = 0; k < 250; k++) {
      const cells: Parameters<typeof grid>[0] = {}
      for (const n of names) cells[n] = pick(3) ? [formula(), 50 + pick(9)] : pick(8) ? pick(9) : '#N/A'
      if (pick(2)) cells.E1 = [`${ref()}+{1;2;3}`, 1, 'E1:E3']
      const first = names[pick(12)]
      let second = first
      while (second === first) second = names[pick(12)]
      const edits = [
        [first, String(pick(12))],
        [second, pick(4) ? String(pick(12)) : ''],
      ]
      const others: Parameters<typeof grid>[0][] = [{ J1: ['{1;2}', 1, 'J1:J2'] }, { J3: ['INDIRECT("J9")', 0] }, { J5: 1 }]
      const unrelated = others[pick(3)]
      const run = async (file: typeof cells, order: string[][]) => {
        const o = await openBook(await sheet(file))
        for (const [r, input] of order) await o.set(0, r, input)
        return (await all(o)).replace(/ ?J\d+=\S+/g, '')
      }
      const want = await run(cells, edits)
      const what = `seed ${k}: ${JSON.stringify(cells)} ${JSON.stringify(edits)}`
      expect([what, await run(cells, [edits[1], edits[0]])]).toEqual([what, want])
      expect([what, await run({ ...cells, ...unrelated }, edits)]).toEqual([what, want])
    }
  }, 120_000)

  test('a change that computes the whole workbook reaches the circles of the file', async () => {
    const o = await openBook(await interest())
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 20, n: 1 }] as never)
    expect(await shown(o, ['B2', 'B3', 'B4'])).toEqual(['0', '0', '0'])
  })
})
