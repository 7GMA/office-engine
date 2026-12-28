/**
 * Gzip files of several members, one after the other, are unpacked whole (#857). Bun's `DecompressionStream` reads them
 * all by itself, those of the browsers do not: what they need is where each member ends (`members`), and e2e/gzip.spec.ts.
 */
import { describe, expect, test } from 'bun:test'
import { deflateRawSync, gzipSync } from 'node:zlib'
import { deflateEnd, gunzip, members } from '../src/core/gzip'
import { Engine } from '../src/core/worker/engine'

const enc = (s: string) => new TextEncoder().encode(s)
const cat = (...parts: Uint8Array[]) => new Uint8Array(Buffer.concat(parts))
const gz = (s: string | Uint8Array, level = 6) => new Uint8Array(gzipSync(s, { level }))
const text = async (b: Uint8Array, limit?: number) => (await gunzip(b, limit)).text()
const DAMAGED = 'The file is damaged: it is a gzip file that does not unpack (an incomplete download or copy?)'

async function open(b: Uint8Array, name: string, params = {}) {
  const events: any[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(new Blob([b as BlobPart]), { name, ...params })
  return { engine, info, events }
}
async function rows(b: Uint8Array, name: string, params = {}) {
  const { engine } = await open(b, name, params)
  await engine.call('xlsx.load', [0])
  await new Promise((r) => setTimeout(r, 40))
  return ((await engine.call('xlsx.block', [0, 0, 20])) as any).rows.map((r: any) => r.cells.map((c: any) => c[1]))
}

/** a member with a header that has all it may have: an extra field, a name, a comment, a checksum of its own (its lower two bytes) */
function dressed(s: string): Uint8Array {
  const head = cat(new Uint8Array([0x1f, 0x8b, 8, 4 + 8 + 16 + 2, 0, 0, 0, 0, 0, 3, 5, 0, 0x1f, 0x8b, 8, 0, 9]), enc('a\0'), enc('b\0'))
  const sum = Bun.hash.crc32(head)
  return cat(head, new Uint8Array([sum & 255, (sum >> 8) & 255]), gz(s).subarray(10))
}

describe('a .gz file of several members', () => {
  test('the CSV of the issue: 3 rows', async () => {
    const log = cat(gz('day,event\n1,start\n'), gz('2,stop\n'))
    expect(members(log)).toEqual([[0, gz('day,event\n1,start\n').length], [gz('day,event\n1,start\n').length, log.length]])
    expect(await rows(log, 'log.csv.gz')).toEqual([['day', 'event'], ['1', 'start'], ['2', 'stop']])
  })

  test('Markdown, and an import into a workbook', async () => {
    const { engine, info } = await open(cat(gz('# One\n\n'), gz('Two\n')), 'a.md.gz')
    expect(info.imported).toBe('markdown')
    expect(await engine.call('plain.source', [])).toBe('# One\n\nTwo\n')
    const book = await open(enc('x\n'), 'x.csv')
    const res: any = await book.engine.call('xlsx.import', [0, new File([cat(gz('a,b\n'), gz('1,2\n')) as BlobPart], 'more.csv.gz'), { name: 'more' }])
    expect(res.sheets.map((s: any) => s.name)).toEqual(['x', 'more'])
    await book.engine.call('xlsx.load', [1])
    await new Promise((r) => setTimeout(r, 40))
    expect(((await book.engine.call('xlsx.block', [1, 0, 5])) as any).rows.length).toBe(2)
  })

  test('a character cut between two members is one', async () => {
    const b = enc('é,ü\n')
    expect(await text(cat(gz(b.subarray(0, 1)), gz(b.subarray(1))))).toBe('é,ü\n')
  })

  test('each kind of block and header, empty members, zeros at the end', async () => {
    const long = 'row,1\n'.repeat(5000)
    expect(await text(cat(gz('stored\n', 0), gz('fixed\n'), gz(long, 9), dressed('dressed\n')))).toBe(`stored\nfixed\n${long}dressed\n`)
    // (bgzip ends a file with an empty member)
    expect(await text(cat(gz('a\n'), gz(''), gz('b\n'), gz('')))).toBe('a\nb\n')
    expect(await text(cat(gz('a\n'), gz('b\n'), new Uint8Array(512)))).toBe('a\nb\n')
    expect(await text(cat(gz('a\n'), new Uint8Array(512)))).toBe('a\n')
    expect(await text(dressed('x'))).toBe('x')
    expect(await text(gz(''))).toBe('')
  })

  test('what looks like a member inside the data of one is not', async () => {
    // (stored: the bytes stand in the file as they are)
    const inner = gz('inner\n')
    const file = cat(gz(inner, 0), gz('next\n'))
    expect(members(file).length).toBe(2)
    expect(new Uint8Array(await (await gunzip(file)).arrayBuffer())).toEqual(cat(inner, enc('next\n')))
    expect(members(gz(inner, 0))).toEqual([[0, gz(inner, 0).length]])
  })

  test('damaged ones say so, not that they could not be fetched', async () => {
    const two = cat(gz('day,event\n'), gz('2,stop\n'))
    const wrong = two.slice()
    wrong[wrong.length - 6] ^= 1
    for (const b of [two.subarray(0, two.length - 3), two.subarray(0, two.length - 12), gz('one').subarray(0, 15), wrong, cat(two, enc('more')), cat(gz('one'), enc('more')), cat(gz('one'), new Uint8Array([0x1f, 0x8b, 8]))]) {
      expect((await gunzip(b).catch((e) => e)).message).toBe(DAMAGED)
    }
    expect((await open(two.subarray(0, two.length - 3), 'log.csv.gz').catch((e) => e)).message).toBe(DAMAGED)
  })

  test('the limit counts all members', async () => {
    const mb = gz(new Uint8Array(1 << 20).fill(65))
    expect((await gunzip(cat(mb, mb), 2 << 20)).size).toBe(2 << 20)
    expect((await gunzip(cat(mb, mb, mb), 2 << 20).catch((e) => e)).message).toBe('The file is too large to open (over 2 MB unpacked)')
    expect((await gunzip(mb, 1000).catch((e) => e)).message).toMatch(/too large/)
  })

  test('the declared type is kept: it may name the encoding', async () => {
    expect((await gunzip(gz('a'), Infinity, 'text/csv;charset=windows-1252')).type).toBe('text/csv;charset=windows-1252')
  })

  test('20,000 small members, and 20 MB in the blocks bgzip writes', async () => {
    const t = performance.now()
    const small = cat(...Array.from({ length: 20_000 }, (_, i) => gz(`${i},x\n`)))
    expect((await text(small)).split('\n').length).toBe(20_001)
    const block = gz(Uint8Array.from({ length: 65_280 }, (_, i) => 97 + ((i * i) % 23)))
    expect((await gunzip(cat(...Array.from({ length: 320 }, () => block)))).size).toBe(320 * 65_280)
    // (0.5 s here)
    expect(performance.now() - t).toBeLessThan(15_000)
  })
})

test('deflateEnd: the end of what zlib writes, whatever is in it; -1 where a byte is missing', () => {
  let x = 7
  const random = (n: number) => (x = (x * 48271) % 2147483647) % n
  for (let k = 0; k < 600; k++) {
    const kind = random(4)
    const data = Uint8Array.from({ length: [0, 1, 6, 400, 5000, 80_000][random(6)] }, (_, i) => (kind === 0 ? random(256) : kind === 1 ? 97 + random(4) : kind === 2 ? 97 + ((i * 7) % 13) : i % 50 ? 100 : random(256)))
    const packed = deflateRawSync(data, { level: random(10), strategy: random(5) })
    const lead = random(9)
    const file = cat(new Uint8Array(lead).fill(7), packed, Uint8Array.from({ length: random(20) }, () => random(256)))
    expect(deflateEnd(file, lead)).toBe(lead + packed.length)
    expect(deflateEnd(file.subarray(0, lead + packed.length - 1), lead)).toBe(-1)
  }
  // (noise is no such data, or ends within the file: it always comes to an end)
  for (let k = 0; k < 3000; k++) {
    const noise = Uint8Array.from({ length: 200 }, () => random(256))
    expect(deflateEnd(noise, 0)).toBeLessThanOrEqual(200)
  }
})
