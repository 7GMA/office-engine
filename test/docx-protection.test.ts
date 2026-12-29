/** Protection, forced tracking and digital signatures of a file (#296) */
import { describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import type { OpenResult } from '../src/core/worker/protocol'
import { bareDocx, para, wordPart } from './docx-builder'
import { caret, load } from './docx-table-harness'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const withSettings = (inner: string) => bareDocx(para('text'), { files: { 'word/settings.xml': wordPart('settings', inner) }, rels: `<Relationship Id="rIdS" Type="${REL}/settings" Target="settings.xml"/>`, types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' })
const infoOf = async (blob: Blob): Promise<OpenResult> => {
  const c = await DocumentClient.open(blob, { worker: false })
  const { info } = c
  c.destroy()
  return info!
}
/** the file with a digital signature as Office writes it (not a valid one: it is not checked) */
async function signed(blob: Blob): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(blob))
  const DS = 'http://schemas.openxmlformats.org/package/2006'
  const rels = (await zip.text('_rels/.rels')).replace('</Relationships>', `<Relationship Id="rIdSig" Type="${DS}/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>`)
  const types = (await zip.text('[Content_Types].xml')).replace(/<Default /, `<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Default `).replace('</Types>', '<Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>')
  return rebuildZip(
    zip,
    new Map([
      ['_rels/.rels', rels],
      ['[Content_Types].xml', types],
      ['_xmlsignatures/origin.sigs', ''],
      ['_xmlsignatures/_rels/origin.sigs.rels', `<Relationships xmlns="${DS}/relationships"><Relationship Id="rId1" Type="${DS}/relationships/digital-signature/signature" Target="sig1.xml"/></Relationships>`],
      ['_xmlsignatures/sig1.xml', '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>'],
    ]),
    blob.type,
  )
}
const names = async (b: Blob) => {
  const zip = await ZipArchive.open(new BlobSource(b))
  return { sig: new OpcPackage(zip).paths().filter((n) => /signature/i.test(n)), rels: await zip.text('_rels/.rels'), types: await zip.text('[Content_Types].xml') }
}

describe('what the settings of a document ask for (#296)', () => {
  test('protection counts when it is enforced', async () => {
    const of = async (attrs: string) => (await infoOf(await withSettings(`<w:documentProtection ${attrs}/>`))).protection
    expect(await of('w:edit="readOnly" w:enforcement="1"')).toEqual({ edit: 'readOnly' })
    expect(await of('w:edit="forms" w:enforcement="true" w:hash="abc=" w:salt="x"')).toEqual({ edit: 'forms', password: true })
    expect(await of('w:edit="comments" w:enforcement="on" w:hashValue="abc="')).toEqual({ edit: 'comments', password: true })
    expect(await of('w:edit="trackedChanges" w:enforcement="1"')).toEqual({ edit: 'trackedChanges' })
    for (const none of ['w:edit="readOnly"', 'w:edit="readOnly" w:enforcement="0"', 'w:edit="none" w:enforcement="1"', 'w:enforcement="1"', 'w:edit="odd" w:enforcement="1"', 'w:formatting="1" w:enforcement="1"']) expect(await of(none)).toBeUndefined()
  })

  test('tracking', async () => {
    expect((await infoOf(await withSettings('<w:trackRevisions/>'))).trackRevisions).toBe(true)
    expect((await infoOf(await withSettings('<w:trackRevisions w:val="0"/>'))).trackRevisions).toBeUndefined()
    expect(await infoOf(await bareDocx(para('a')))).not.toContainAnyKeys(['trackRevisions', 'protection', 'signed'])
  })
})

describe('a digital signature (#296)', () => {
  test('of a document: kept while nothing is changed, taken out with all that belongs to it once something is, and said once', async () => {
    const d = await load(await signed(await bareDocx(para('text'))))
    const said: string[] = []
    d.client.on('warning', (w) => said.push(w.text))
    expect(d.client.info!.signed).toBe(true)
    expect((await names(await d.save())).sig.length).toBe(3)
    expect(said).toEqual([])
    d.ed.input.lastSel = caret('0', 4)
    const p = d.ed.para('0')!
    d.ed.replace(['0'], [{ ...p, runs: [{ t: 'text', text: 'other', s: {} }], edited: true }], caret('0', 5))
    const out = await names(await d.save())
    expect(out.sig).toEqual([])
    expect(out.rels).not.toContain('signature')
    expect(out.rels).toContain('officeDocument')
    expect(out.types).not.toContain('_xmlsignatures')
    await d.save()
    expect(said.length).toBe(1)
    expect(said[0]).toContain('digital signature')
    const print = (c: DocumentClient) => c.call('collab.digest')
    const next = await d.reopen()
    // (two copies of a shared document: this one had the signature, the other was opened without)
    expect(await print(next.client)).toBe(await print(d.client))
    expect(next.client.info!.signed).toBeUndefined()
    next.close()
    d.close()
  })

  test('of a workbook and of a presentation too', async () => {
    for (const [file, edit] of [
      ['sample.xlsx', (c: DocumentClient) => c.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'changed' }])],
      ['sample.pptx', (c: DocumentClient) => c.call('pptx.slides', { op: 'move', from: 0, to: 1 })],
    ] as const) {
      const c = await DocumentClient.open(await signed(new Blob([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()])), { worker: false })
      expect(c.info!.signed).toBe(true)
      expect((await names((await c.call('save')) as Blob)).sig.length).toBe(3)
      await edit(c)
      const out = await names((await c.call('save')) as Blob)
      expect([file, out.sig, /_xmlsignatures/.test(out.rels + out.types)]).toEqual([file, [], false])
      c.destroy()
    }
  })
})
