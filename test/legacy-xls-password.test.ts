import { describe, expect, test } from 'bun:test'
import { Rc4 } from '../src/core/crypto/rc4'
import { PASSWORD_MESSAGE } from '../src/core/filetype'
import { convertBiff, convertCfb } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeCfb } from './cfb-writer'
import { cryptoApiXls, type CryptoApiOptions } from './encrypt'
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
    const xor = rec(0x002f, u16(0), u16(0x1234), u16(0x5678))
    const biff5 = rec(0x002f, u16(0x1234), u16(0x5678))
    const other = [{ version: [4, 3] as [number, number] }, { algId: 0x660e }].map((o) => rec(0x002f, cryptoApiXls('a', o).filePass))
    for (const record of [xor, biff5, ...other]) {
      const e = await convertCfb(writeCfb({ Workbook: workbookStream({ ...book, head: [record] }) }), 'a').catch((x) => x)
      expect(e.message).toBe(PASSWORD_MESSAGE)
      expect(e.code).toBeUndefined()
    }
  })

  test('a cut-short or nonsense description is a damaged file', async () => {
    const { filePass } = cryptoApiXls('a')
    const huge = filePass.slice()
    huge.set([0xff, 0xff, 0xff, 0x7f], 10) // headerSize
    const bad = [rec(0x002f, filePass.subarray(0, 40)), rec(0x002f, cryptoApiXls('a', { old: true }).filePass.subarray(0, 40)), rec(0x002f, huge), rec(0x002f, cryptoApiXls('a', { keyBits: 48 + 4 }).filePass), rec(0x002f, u16(1))]
    for (const record of bad) {
      await expect(convertCfb(writeCfb({ Workbook: workbookStream({ ...book, head: [record] }) }), 'a')).rejects.toThrow('The file is damaged')
    }
  })
})
