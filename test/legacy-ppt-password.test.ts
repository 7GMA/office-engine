import { describe, expect, test } from 'bun:test'
import { PASSWORD_MESSAGE } from '../src/core/filetype'
import { convertCfb } from '../src/core/legacy'
import { Cfb } from '../src/core/legacy/cfb'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeCfb } from './cfb-writer'
import { cryptoApiPpt, type CryptoApiOptions } from './encrypt'
import { cat, defaultMaster, P, png, PptBuilder, rec, shape, TX, u32 } from './ppt-builder'

// two saves, the second with another first slide; pictures with one id, two ids and the header of a metafile
function build(crypt?: PptBuilder['crypt']) {
  const b = new PptBuilder()
  b.crypt = crypt
  const one = b.picture(png(4, 4))
  const two = b.rawBlip(rec(0xf01e, cat(new Uint8Array(32).fill(9), [0xff], png(6, 6)), 0x6e1))
  const emf = cat(u32(1), new Uint8Array(84))
  const meta = b.rawBlip(rec(0xf01a, cat(new Uint8Array(16).fill(7), u32(emf.length), new Uint8Array(24), u32(emf.length), [0xfe, 0xfe], emf), 0x3d4))
  b.master(defaultMaster())
  const pictures = [one, two, meta].map((pib, i) => shape({ spt: 75, at: [500 * i, 100, 400, 400], props: [[P.pib, pib]] }))
  b.slide({ shapes: pictures })
  b.slide({ shapes: [shape({ spt: 1, at: [432, 173, 4896, 720], ph: [0x0d, 0], outline: 0 })], texts: [{ type: TX.title, paras: ['Second slide'] }] })
  b.edit(new Map([[b.ids.slides[0], b.slideRecord(0)]]))
  return b.build()
}
const file = (password: string, opts?: CryptoApiOptions, token = true) => build({ ...cryptoApiPpt(password, opts), token })

async function parts(pptx: Blob) {
  const zip = await ZipArchive.open(new BlobSource(pptx))
  return Promise.all(zip.list().map(async (e) => [e.name, Buffer.from(await zip.bytes(e.name)).toString('latin1')]))
}
const plain = async () => parts((await convertCfb(build())).file)

describe('ppt: password', () => {
  test('an encrypted presentation opens with its password, as the one without', async () => {
    const given = file('secret 1')
    const before = given.slice()
    const out = await convertCfb(given, 'secret 1')
    expect(out.encrypted).toBe(true)
    const got = await parts(out.file)
    expect(got).toEqual(await plain())
    expect(got.filter(([name]) => /^ppt\/media\/.*\.(png|emf)$/.test(name)).length).toBe(3)
    expect(given).toEqual(before)
    // 40-bit keys, a password of another script
    expect(await parts((await convertCfb(file('\uC554\uD638', { keyBits: 40 }), '\uC554\uD638')).file)).toEqual(await plain())
  })

  test('one whose Current User stream says that it is not encrypted, too', async () => {
    const out = await convertCfb(file('a', {}, false), 'a')
    expect(out.encrypted).toBe(true)
    expect(await parts(out.file)).toEqual(await plain())
    await expect(convertCfb(file('a', {}, false))).rejects.toMatchObject({ code: 'password-required' })
  })

  test('without the password, or with another, the error says so', async () => {
    await expect(convertCfb(file('secret'))).rejects.toMatchObject({ code: 'password-required' })
    await expect(convertCfb(file('secret'), 'Secret')).rejects.toMatchObject({ code: 'wrong-password' })
  })

  test('the engine opens it and says that it was encrypted', async () => {
    const info = await new Engine(() => {}).open(new Blob([file('secret')]), { name: 'deck.ppt', password: 'secret' })
    expect(info).toMatchObject({ kind: 'pptx', converted: 'ppt', encrypted: true })
  })

  test('an encryption not read is said to be protected, and no password is asked for', async () => {
    const e = await convertCfb(file('a', { version: [4, 3] }), 'a').catch((x) => x)
    expect(e.message).toBe(PASSWORD_MESSAGE)
    expect(e.code).toBeUndefined()
  })

  test('pictures that cannot be decrypted are left out; damaged streams fail with an error or open', async () => {
    const cfb = Cfb.open(file('a'))
    const doc = cfb.stream('PowerPoint Document')!
    const user = cfb.stream('Current User')!
    const open = (d: Uint8Array, Pictures: Uint8Array) => convertCfb(writeCfb({ 'PowerPoint Document': d, 'Current User': user, Pictures }), 'a')
    expect((await open(doc, new Uint8Array(3000).fill(0x55))).encrypted).toBe(true)
    let seed = 7
    const rand = (n: number) => (seed = (seed * 1103515245 + 12345) >>> 0) % n
    for (let k = 0; k < 60; k++) {
      const d = doc.slice()
      for (let i = 0; i < 8; i++) d[rand(d.length)] = rand(256)
      const e = await open(d, cfb.stream('Pictures')!).catch((x) => x)
      expect(e.file ?? e).toBeInstanceOf(e.file ? Blob : Error)
    }
  })
})
