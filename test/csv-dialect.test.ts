/** A CSV or TSV is downloaded in the form it was opened in: separator, decimal mark, quotes, line breaks, encoding (#404) */
import { describe, expect, test } from 'bun:test'
import { convert } from '../packages/convert/src/convert'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { encoderOf } from '../src/core/textfile'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import type { OpenParams } from '../src/core/worker/protocol'
import type { ShownSigns } from '../src/core/xlsx/numfmt'
import { book, rows } from './xlsx-builder'

const DE: ShownSigns = { decimal: ',', group: '.', date: 'dd.mm.yyyy' }

async function open(file: string | Uint8Array | Blob, name = 'a.csv', params: OpenParams = {}) {
  const engine = new Engine(() => {})
  await engine.open(new File([file as BlobPart], name), params)
  const loaded = async (sheet: number) => {
    await engine.call('xlsx.load', [sheet])
    while (!(engine as any).xlsx.sheetsData.get(sheet)?.done) await new Promise((r) => setTimeout(r, 2))
  }
  await loaded(0)
  const blob = async (as = 'csv', sheet = 0, signs?: ShownSigns) => {
    await loaded(sheet)
    return (await engine.call('xlsx.text', [sheet, as, undefined, signs])) as Blob
  }
  const bytes = async (as?: string, sheet?: number) => new Uint8Array(await (await blob(as, sheet)).arrayBuffer())
  /** the text with its byte order mark, which `Blob.text()` leaves out */
  const text = async (as?: string, sheet?: number, signs?: ShownSigns) => new TextDecoder('utf-8', { ignoreBOM: true }).decode(await (await blob(as, sheet, signs)).arrayBuffer())
  const set = (r: number, c: number, input: string, sheet = 0) => engine.call('xlsx.set', [sheet, [{ r, c, input }]])
  return { engine, blob, bytes, text, set }
}

describe('a CSV that was opened, downloaded as CSV', () => {
  test('nothing changed: the same file', async () => {
    for (const file of [
      'name;price\nAlpha;12,5\n',
      'name;price\r\nAlpha;12,5\r\n',
      '\uFEFFname;price\r\nAlpha;12,5\r\n',
      'name;price\nAlpha;12.5\nBeta;3\n',
      'name,price\nAlpha,12.5\n',
      'name,price\rAlpha,12.5\r',
      'name,price\nAlpha,12.5',
      '"name";"price"\n"Alpha";"12,5"\n"";"3"\n',
      '"name","price"\n"Alpha",12.5\n"007",3\n',
      'name,"a, b"\nx,1\n',
      '"a, b"\n"c, d"\n',
      'Größe;1\n',
      'one',
    ])
      expect([file, await (await open(file)).text()]).toEqual([file, file])
    const tsv = 'name\tprice\nAlpha\t12.5\nBeta\t1,5\n'
    expect(await (await open(tsv, 'a.tsv')).text('tsv')).toBe(tsv)
  })

  test('what is typed, computed or given a format is written with the decimal mark of the file', async () => {
    const o = await open('name;price\nAlpha;12,5\nBeta;2\n')
    await o.set(3, 0, 'Sum')
    await o.set(3, 1, '=SUM(B2:B3)')
    await o.set(4, 1, '1234.5')
    await o.engine.call('xlsx.format', [0, { r0: 4, c0: 1, r1: 4, c1: 1 }, { numFmt: '#,##0.00' }])
    await o.set(5, 0, 'a;b')
    expect(await o.text()).toBe('name;price\nAlpha;12,5\nBeta;2\nSum;14,5\n;1.234,50\n"a;b";\n')
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await o.text()).toBe('name;price\nAlpha;12,5\nBeta;2\nSum;14,5\n;1234,5\n')
  })

  test('a number with the other decimal mark keeps it: 1.234 among decimal commas is no 1,234', async () => {
    const file = 'item;amount;version\na;12,5;1.5\nb;1.234;2.25\nc;7,25;1.5\nd;0,75;3,5\ne;1,75;4,5\n'
    const o = await open(file)
    expect(await o.text()).toBe(file)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 1, c0: 0, r1: 5, c1: 2 }, col: 0, desc: true } as never])
    expect((await o.text()).trim().split('\n').slice(1).reverse()).toEqual(file.trim().split('\n').slice(1))
  })

  test('the encoding: Windows-1252, Windows-1258, UTF-16; a letter it does not have makes it UTF-8 with its mark', async () => {
    const vi = 'Họ tên;Điểm\nChị Hạnh;8,5\nBị cụ;9\n'.normalize('NFC')
    for (const [encoding, text] of [['windows-1252', 'Café;n\nMüller;12,5\nZoë;3\n'], ['windows-1258', vi]] as const) {
      const bytes = encoderOf(encoding)!(text)!
      const o = await open(bytes)
      expect(new TextDecoder(encoding).decode(await o.bytes()).normalize('NFC')).toBe(text)
      expect((await o.blob()).type).toBe(`text/csv;charset=${encoding}`)
      await o.set(3, 0, '€ 東')
      const now = await o.text()
      expect(now).toBe('\uFEFF' + text + '€ 東;\n')
      expect((await o.blob()).type).toBe('text/csv')
    }
    const wide = encoderOf('utf-16le')!('\uFEFFname;Größe\r\na;1,5\r\n')!
    expect([...(await (await open(wide)).bytes())]).toEqual([...wide])
  })

  test('a file of ASCII letters gets the mark with the first other letter, so that Excel reads it', async () => {
    const o = await open('name,n\nAda,1\n')
    await o.set(2, 0, 'Müller')
    expect(await o.text()).toBe('\uFEFFname,n\nAda,1\nMüller,\n')
    const u = await open('name,n\nZoë,1\n')
    await u.set(2, 0, 'Müller')
    expect(await u.text()).toBe('name,n\nZoë,1\nMüller,\n')
  })

  test('a sheet read by pages, its later rows too', async () => {
    const file = 'name;n;m\r\n'.replace(/\w+/g, '"$&"') + Array.from({ length: 3000 }, (_, i) => `"row ${i}";${i % 7},5;${i === 2900 ? '1.234' : '2,25'}`).join('\r\n')
    const o = await open(file, 'a.csv', { residentCells: 600, pageRows: 50 })
    expect(await o.text()).toBe(file)
    const letters = await open(file + '\r\n"Zoë";1,5;1', 'a.csv', { residentCells: 600, pageRows: 50 })
    expect(await letters.text()).toBe(file + '\r\n"Zoë";1,5;1')
  })

  test('a duplicate, a new sheet and an imported one', async () => {
    const o = await open('a;b\n1,5;2\n')
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 } as never])
    expect(await o.text('csv', 1)).toBe('a;b\n1,5;2\n')
    await o.engine.call('xlsx.bookOp', [{ op: 'add', after: 1 } as never])
    await o.set(0, 0, '1.5', 2)
    await o.set(0, 1, 'x', 2)
    expect(await o.text('csv', 2)).toBe('1,5;x\n')
    await o.engine.call('xlsx.import', [2, new File(['p,q\n1.5,2\n'], 'more.csv') as never, { name: 'more' }])
    expect(await o.text('csv', 3)).toBe('p,q\n1.5,2\n')
  })

  test('as the other kind of file, or with a separator asked for: as it was', async () => {
    const o = await open('a;b\n1,5;2\n')
    expect(await o.text('tsv')).toBe('\uFEFFa\tb\r\n1.5\t2\r\n')
    expect(await o.text(',')).toBe('\uFEFFa,b\r\n1.5,2\r\n')
    expect(await o.text(';')).toBe('\uFEFFa;b\r\n1.5;2\r\n')
    expect(await (await open('a\tb\n1.5\t2\n', 'a.tsv')).text()).toBe('\uFEFFa,b\r\n1.5,2\r\n')
  })

  test('random files, in every form, come out as they went in', async () => {
    let seed = 404
    const rnd = (n: number) => (seed = (seed * 1664525 + 1013904223) % 4294967296) % n
    const pick = <T,>(a: readonly T[]) => a[rnd(a.length)]
    for (let k = 0; k < 400; k++) {
      const sep = pick([',', ';', '\t'])
      const decimal = sep === ';' ? pick([',', '.']) : '.'
      const eol = pick(['\n', '\r\n', '\r'])
      const quotes = pick(['needed', 'texts', 'all'])
      const cols = 2 + rnd(3)
      const field = (v: string | number) => {
        const t = typeof v === 'number' ? String(v).replace('.', decimal) : v
        return quotes === 'all' || (quotes === 'texts' && typeof v === 'string') || t.includes(sep) || /["\r\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t
      }
      const text = () => 'T' + Array.from({ length: rnd(9) }, () => pick(['a', ' b', '"', ',', ';', '\n', 'é', 'x', '\t'])).join('') + '.'
      // (a head with the most of the separator, and a decimal, so that the form can be told)
      const grid: (string | number)[][] = [Array.from({ length: cols }, (_, c) => `h${c}`), Array.from({ length: cols }, () => rnd(100) + 0.5)]
      for (let r = rnd(12); r > 0; r--) grid.push(Array.from({ length: cols }, () => (rnd(2) ? text() : (rnd(2e6) - 1e6) / 100)))
      const file = (rnd(2) ? '\uFEFF' : '') + grid.map((r) => r.map(field).join(sep)).join(eol) + (rnd(3) ? eol : '')
      const tsv = sep === '\t'
      expect(await (await open(file, tsv ? 'a.tsv' : 'a.csv')).text(tsv ? 'tsv' : 'csv')).toBe(file)
    }
  }, 60_000)
})

describe('a workbook that was no text file', () => {
  const make = () => book({ sheets: [{ name: 'S', rows: rows([['name', 'price'], ['a;b', 12.5]]) }] })

  test('has semicolons and decimal commas for a reader with a decimal comma, else commas and points', async () => {
    const o = await open(await make(), 'a.xlsx')
    expect(await o.text()).toBe('\uFEFFname,price\r\na;b,12.5\r\n')
    expect(await o.text('csv', 0, { decimal: '.', group: ',' })).toBe('\uFEFFname,price\r\na;b,12.5\r\n')
    expect(await o.text('csv', 0, DE)).toBe('\uFEFFname;price\r\n"a;b";12,5\r\n')
    // (read again, 12,5 between tabs would be a text)
    expect(await o.text('tsv', 0, DE)).toBe('\uFEFFname\tprice\r\na;b\t12.5\r\n')
    await o.set(2, 0, '2024-03-31')
    await o.set(2, 1, '-1234.5')
    await o.engine.call('xlsx.format', [0, { r0: 2, c0: 1, r1: 2, c1: 1 }, { numFmt: '#,##0.00' }])
    expect((await o.text('csv', 0, DE)).split('\r\n')[2]).toBe('2024-03-31;-1.234,50')
  })
})

test('the converter: csv to csv', async () => {
  const file = 'name;price\nAlpha;12,5\n'
  const out = await convert(new TextEncoder().encode(file), { name: 'prices.csv', to: 'csv' })
  expect(new TextDecoder('utf-8', { ignoreBOM: true }).decode(out.data)).toBe(file)
})

test('in a room every copy that opened the file writes it so', async () => {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(new File(['a;b\n1,5;2\n'], 'a.csv'), { worker: false } as never)
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settled = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
  }
  await settled()
  await a.client.call('xlsx.set', 0, [{ r: 2, c: 0, input: '7.25' }])
  await settled()
  for (const x of [a, b]) expect(await ((await x.client.call('xlsx.text', 0, 'csv')) as Blob).text()).toBe('a;b\n1,5;2\n7,25;\n')
  expect(await a.client.direct('collab.digest')).toEqual(await b.client.direct('collab.digest'))
  for (const x of [a, b]) x.collab.close()
})
