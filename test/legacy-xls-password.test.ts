import { describe, expect, test } from 'bun:test'
import { Rc4 } from '../src/core/crypto/rc4'
import { xorKeys } from '../src/core/crypto/xor'
import { PASSWORD_MESSAGE } from '../src/core/filetype'
import { convertBiff, convertCfb } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeCfb } from './cfb-writer'
import { cryptoApiXls, xorXls, type CryptoApiOptions } from './encrypt'
import { label, number, rec, u16, workbookStream, type BookSpec } from './xls-builder'

// two sheets, the first past a few blocks of 1024 bytes, with records of all sizes across their ends
const book: BookSpec = {
  sst: [],
  sheets: [
    { name: 'First', records: Array.from({ length: 300 }, (_, r) => [number(r, 0, r * 1.5), label(r, 1, 'row '.repeat(1 + (r % 9)))]).flat() },
    { name: 'Second', records: [label(0, 0, 'the end')] },
  ],
}

function encrypted(password: string, opts?: CryptoApiOptions) {
  const c = cryptoApiXls(password, opts)
  return c.encrypt(workbookStream({ ...book, head: [rec(0x002f, c.filePass)] }))
}
const file = (password: string, opts?: CryptoApiOptions) => writeCfb({ Workbook: encrypted(password, opts) })

/** with XOR obfuscation; `biff5`: the record as Excel 5.0/95 writes it; `last`: another 16th byte */
function xorFile(password: string, { biff5 = false, last, given = book }: { biff5?: boolean; last?: number; given?: BookSpec } = {}) {
  const { key, verifier, bytes } = xorKeys(password)
  if (last !== undefined) bytes[15] = last
  const record = biff5 ? rec(0x002f, u16(key), u16(verifier)) : rec(0x002f, u16(0), u16(key), u16(verifier))
  return writeCfb({ Workbook: xorXls(workbookStream({ ...given, head: [record] }), bytes) })
}

async function parts(xlsx: Blob) {
  const zip = await ZipArchive.open(new BlobSource(xlsx))
  return Promise.all(zip.list().map(async (e) => [e.name, await zip.text(e.name)]))
}
const plain = async () => parts((await convertCfb(writeCfb({ Workbook: workbookStream(book) }))).file)

describe('xls: password', () => {
  test('RC4 gives the published bytes', () => {
    const out = new Rc4(new TextEncoder().encode('Key')).apply(new TextEncoder().encode('Plaintext'))
    expect(Buffer.from(out).toString('hex')).toBe('bbf316e8d940af0ad3')
  })

  test('an encrypted workbook opens with its password, as the one without', async () => {
    const out = await convertCfb(file('secret 1'), 'secret 1')
    expect(out.encrypted).toBe(true)
    expect(await parts(out.file)).toEqual(await plain())
  })

  test('40-bit keys and a password of another script', async () => {
    const out = await convertCfb(file('\uC554\uD638', { keyBits: 40 }), '\uC554\uD638')
    expect(await parts(out.file)).toEqual(await plain())
  })

  test('the 40-bit RC4 of Excel 97', async () => {
    const out = await convertCfb(file('secret 1', { old: true }), 'secret 1')
    expect(out.encrypted).toBe(true)
    expect(await parts(out.file)).toEqual(await plain())
    await expect(convertCfb(file('secret', { old: true }))).rejects.toMatchObject({ code: 'password-required' })
    await expect(convertCfb(file('secret', { old: true }), 'Secret')).rejects.toMatchObject({ code: 'wrong-password' })
    expect((await convertCfb(file('VelvetSweatshop', { old: true }))).encrypted).toBeUndefined()
  })

  test('XOR obfuscation', async () => {
    for (const given of [xorFile('secret 1'), xorFile('secret 1', { biff5: true }), xorFile('secret 1', { last: 0xa2 })]) {
      const out = await convertCfb(given, 'secret 1')
      expect(out.encrypted).toBe(true)
      expect(await parts(out.file)).toEqual(await plain())
    }
    await expect(convertCfb(xorFile('secret'))).rejects.toMatchObject({ code: 'password-required' })
    for (const other of ['Secret', '']) await expect(convertCfb(xorFile('secret'), other)).rejects.toMatchObject({ code: 'wrong-password' })
    expect((await convertCfb(xorFile('VelvetSweatshop'))).encrypted).toBeUndefined()
  })

  test('XOR obfuscation of a workbook with pictures: white, of 4 bytes a pixel, compressed', async () => {
    let seed = 1
    const pictures: Record<string, (i: number) => number> = {
      white: () => 255,
      'white, the 4th byte 0': (i) => (i % 4 === 3 ? 0 : 255),
      'blue, the 4th byte 255': (i) => [200, 90, 30, 255][i % 4],
      // (any byte as frequent as another)
      compressed: () => (seed = (seed * 48271) % 0x7fffffff) >>> 23,
    }
    for (const [name, byte] of Object.entries(pictures))
      for (const type of [0x007f, 0x00eb])
        // (`shift`: the place in the stream goes by it)
        for (const shift of [0, 1, 2, 3]) {
          const data = Array.from({ length: 5 }, () => Uint8Array.from({ length: 8000 }, (_, i) => byte(i)))
          const records = [rec(0x005c, new Uint8Array(shift)), ...data.map((d, i) => rec(i ? 0x003c : type, d))]
          const given = { ...book, sheets: book.sheets.map((s) => ({ ...s, records: [...s.records!, ...records] })) }
          // (as the specification has the 16th byte, and another)
          for (const last of [undefined, 0xa2]) expect([name, await parts((await convertCfb(xorFile('secret 1', { last, given }), 'secret 1')).file)]).toEqual([name, await plain()])
        }
  })

  test('without the password, or with another, the error says so', async () => {
    await expect(convertCfb(file('secret'))).rejects.toMatchObject({ code: 'password-required' })
    await expect(convertCfb(file('secret'), 'Secret')).rejects.toMatchObject({ code: 'wrong-password' })
    await expect(convertCfb(file('secret'), '')).rejects.toMatchObject({ code: 'wrong-password' })
  })

  test("a workbook Excel encrypted with its own password opens without asking, and counts as one without", async () => {
    const out = await convertCfb(file('VelvetSweatshop'))
    expect(out.encrypted).toBeUndefined()
    expect(await parts(out.file)).toEqual(await plain())
  })

  test('a stream outside a compound file, which is left as it was given', async () => {
    const stream = encrypted('secret')
    const given = stream.slice()
    expect(await parts((await convertBiff(stream, 'secret')).file)).toEqual(await plain())
    expect(stream).toEqual(given)
  })

  test('the engine opens it and says that it was encrypted', async () => {
    const engine = new Engine(() => {})
    const info = await engine.open(new Blob([file('secret')]), { name: 'book.xls', password: 'secret' })
    expect(info).toMatchObject({ kind: 'xlsx', converted: 'xls', encrypted: true })
  })

  test('an encryption not read is said to be protected, and no password is asked for', async () => {
    const other = [{ version: [4, 3] as [number, number] }, { algId: 0x660e }].map((o) => rec(0x002f, cryptoApiXls('a', o).filePass))
    for (const record of [rec(0x002f, u16(2), u16(0x1234), u16(0x5678)), ...other]) {
      const e = await convertCfb(writeCfb({ Workbook: workbookStream({ ...book, head: [record] }) }), 'a').catch((x) => x)
      expect(e.message).toBe(PASSWORD_MESSAGE)
      expect(e.code).toBeUndefined()
    }
  })

  test('a cut-short or nonsense description is a damaged file', async () => {
    const { filePass } = cryptoApiXls('a')
    const huge = filePass.slice()
    huge.set([0xff, 0xff, 0xff, 0x7f], 10) // headerSize
    const bad = [rec(0x002f, filePass.subarray(0, 40)), rec(0x002f, cryptoApiXls('a', { old: true }).filePass.subarray(0, 40)), rec(0x002f, huge), rec(0x002f, cryptoApiXls('a', { keyBits: 48 + 4 }).filePass), rec(0x002f, u16(1)), rec(0x002f, u16(0), u16(0x1234), [0])]
    for (const record of bad) {
      await expect(convertCfb(writeCfb({ Workbook: workbookStream({ ...book, head: [record] }) }), 'a')).rejects.toThrow('The file is damaged')
    }
  })
})
