import { describe, expect, test } from 'bun:test'
import { xorKeys } from '../src/core/crypto/xor'
import { PASSWORD_MESSAGE } from '../src/core/filetype'
import { convertCfb } from '../src/core/legacy'
import { Cfb } from '../src/core/legacy/cfb'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeCfb } from './cfb-writer'
import { DocBuilder, STYLES } from './doc-builder'
import { cryptoApiDoc, xorDoc, type CryptoApiOptions } from './encrypt'

// text over many blocks of 512 bytes, a footnote and a picture: all three streams are read
function build(head?: Uint8Array) {
  const d = new DocBuilder()
  if (head) {
    d.encrypted = true
    d.tableHead = head
  }
  d.p('Heading', STYLES.heading1)
  for (let i = 0; i < 60; i++) d.p(`Paragraph ${i}: ${'some text '.repeat(1 + (i % 7))}`)
  d.p([{ text: 'With a note' }, d.footnote('the note'), d.picture(Uint8Array.from({ length: 1500 }, (_, i) => (i < 8 ? [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a][i] : i & 255)), 200, 200)])
  return d.build()
}

function file(password: string, opts?: CryptoApiOptions) {
  const c = cryptoApiDoc(password, opts)
  const cfb = Cfb.open(build(c.info))
  return writeCfb({
    WordDocument: c.encrypt(cfb.stream('WordDocument')!, 68),
    '1Table': c.encrypt(cfb.stream('1Table')!, c.info.length),
    Data: c.encrypt(cfb.stream('Data')!),
  })
}

/** with XOR obfuscation: nothing in the table stream, a flag, the key and the verifier in the FIB */
function xorFile(password: string) {
  const { key, verifier, bytes } = xorKeys(password)
  const cfb = Cfb.open(build(new Uint8Array(0)))
  const wd = cfb.stream('WordDocument')!
  wd[0x0b] |= 0x80
  wd.set([verifier & 255, verifier >> 8, key & 255, key >> 8], 0x0e)
  return writeCfb({ WordDocument: xorDoc(wd, bytes, 68), '1Table': xorDoc(cfb.stream('1Table')!, bytes), Data: xorDoc(cfb.stream('Data')!, bytes) })
}

async function parts(docx: Blob) {
  const zip = await ZipArchive.open(new BlobSource(docx))
  return Promise.all(zip.list().map(async (e) => [e.name, Buffer.from(await zip.bytes(e.name)).toString('latin1')]))
}
const plain = async () => parts((await convertCfb(build())).file)

describe('doc: password', () => {
  test('an encrypted document opens with its password, as the one without', async () => {
    const given = file('secret 1')
    const before = given.slice()
    const out = await convertCfb(given, 'secret 1')
    expect(out.encrypted).toBe(true)
    const got = await parts(out.file)
    expect(got).toEqual(await plain())
    expect(got.some(([name]) => name.startsWith('word/media/'))).toBe(true)
    expect(given).toEqual(before)
    // 40-bit keys, a password of another script
    expect(await parts((await convertCfb(file('\uC554\uD638', { keyBits: 40 }), '\uC554\uD638')).file)).toEqual(await plain())
  })

  test('the 40-bit RC4 of Word 97', async () => {
    const out = await convertCfb(file('secret 1', { old: true }), 'secret 1')
    expect(out.encrypted).toBe(true)
    expect(await parts(out.file)).toEqual(await plain())
    await expect(convertCfb(file('secret', { old: true }))).rejects.toMatchObject({ code: 'password-required' })
    await expect(convertCfb(file('secret', { old: true }), 'Secret')).rejects.toMatchObject({ code: 'wrong-password' })
  })

  test('XOR obfuscation', async () => {
    const out = await convertCfb(xorFile('secret 1'), 'secret 1')
    expect(out.encrypted).toBe(true)
    expect(await parts(out.file)).toEqual(await plain())
    await expect(convertCfb(xorFile('secret'))).rejects.toMatchObject({ code: 'password-required' })
    await expect(convertCfb(xorFile('secret'), 'Secret')).rejects.toMatchObject({ code: 'wrong-password' })
  })

  test('without the password, or with another, the error says so', async () => {
    await expect(convertCfb(file('secret'))).rejects.toMatchObject({ code: 'password-required' })
    await expect(convertCfb(file('secret'), 'Secret')).rejects.toMatchObject({ code: 'wrong-password' })
  })

  test('the engine opens it and says that it was encrypted', async () => {
    const info = await new Engine(() => {}).open(new Blob([file('secret')]), { name: 'report.doc', password: 'secret' })
    expect(info).toMatchObject({ kind: 'docx', converted: 'doc', encrypted: true })
  })

  test('an encryption not read is said to be protected, and no password is asked for', async () => {
    const e = await convertCfb(build(cryptoApiDoc('a', { version: [4, 3] }).info), 'a').catch((x) => x)
    expect(e.message).toBe(PASSWORD_MESSAGE)
    expect(e.code).toBeUndefined()
  })

  test('without its table stream, or with a cut-short description, it is a damaged file', async () => {
    const c = cryptoApiDoc('a')
    const cfb = Cfb.open(build(c.info))
    const WordDocument = cfb.stream('WordDocument')!
    await expect(convertCfb(writeCfb({ WordDocument }), 'a')).rejects.toThrow('damaged')
    await expect(convertCfb(writeCfb({ WordDocument, '1Table': c.info.subarray(0, 60) }), 'a')).rejects.toThrow('damaged')
  })
})
