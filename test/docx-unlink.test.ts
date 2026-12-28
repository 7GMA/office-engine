import { afterEach, describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = `<Relationship Id="rId50" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`
const styles =
  '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Red"><w:name w:val="Red"/><w:rPr><w:color w:val="C00000"/><w:u w:val="single"/></w:rPr></w:style>'

async function open(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const runs = () => (st.blocks[0] as Paragraph).runs as RRun[]
  const sel = (a = 0, b = plen(runs())): Sel => ({ a: { pa: '0', o: a }, f: { pa: '0', o: b } })
  const settle = async () => {
    while (ed.busy) await new Promise((r) => setTimeout(r, 5))
    await new Promise((r) => setTimeout(r, 20))
  }
  /** colour and underline of each stretch of text, as shown */
  const look = () => {
    const out: [string, string, string][] = []
    for (const r of runs()) {
      if (r.t !== 'text') continue
      const s = r.s as { color?: string; u?: string }
      const next: [string, string, string] = [r.text!, s.color?.toLowerCase() ?? '-', s.u ?? '-']
      const last = out[out.length - 1]
      if (last && last[1] === next[1] && last[2] === next[2]) last[0] += next[0]
      else out.push(next)
    }
    return out
  }
  /** the saved body, and the look of the file opened again (which the editing copy must already show) */
  const saved = async () => {
    await settle()
    const blob = (await client.call('save')) as Blob
    const xml = await (await ZipArchive.open(new BlobSource(blob))).text('word/document.xml')
    const file = await open(blob)
    expect(look()).toEqual(file.look())
    return { xml: xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr')), look: file.look() }
  }
  return { client, st, ed, sel, settle, look, saved }
}

const r = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const link = (inner: string) => `<w:hyperlink r:id="rId50">${inner}</w:hyperlink>`
const doc = (inner: string, pPr = '') => bareDocx(`<w:p>${pPr}${inner}</w:p>`, { rels, styles })
const BLUE = '<w:color w:val="0563C1"/><w:u w:val="single"/>'
const STYLE = '<w:rStyle w:val="Hyperlink"/>'

describe('a link taken off', () => {
  test("leaves the author's own colour and underline", async () => {
    const x = await open(await doc(link(r('mine', '<w:color w:val="C00000"/>'))))
    await x.ed.setLink(null, x.sel())
    const out = await x.saved()
    expect(out.xml).toContain('<w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t xml:space="preserve">mine</w:t></w:r>')
    expect(out.look).toEqual([['mine', '#c00000', '-']])
  })

  test("leaves a styled heading its style's look, writing neither auto nor none", async () => {
    const x = await open(await doc(link(r('title')), '<w:pPr><w:pStyle w:val="Red"/></w:pPr>'))
    await x.ed.setLink(null, x.sel())
    const out = await x.saved()
    expect(out.xml).not.toContain('<w:color')
    expect(out.xml).not.toContain('<w:u ')
    expect(out.look).toEqual([['title', '#c00000', 'single']])
  })

  test('takes the Hyperlink style off, and nothing else', async () => {
    const x = await open(await doc(link(r('a', STYLE) + r('b', `${STYLE}<w:b/>`) + r('c', `${STYLE}<w:color w:val="C00000"/>`))))
    await x.ed.setLink(null, x.sel())
    const out = await x.saved()
    expect(out.xml).not.toContain('rStyle')
    expect(out.xml).toContain('<w:rPr><w:b/></w:rPr>')
    expect(out.xml).toContain('<w:rPr><w:color w:val="C00000"/></w:rPr>')
    expect(out.look).toEqual([['ab', '-', '-'], ['c', '#c00000', '-']])
  })

  test('takes off the blue underline of an inserted link', async () => {
    const x = await open(await doc(link(r('there', BLUE))))
    await x.ed.setLink(null, x.sel())
    const out = await x.saved()
    expect(out.xml).not.toContain('<w:color')
    expect(out.xml).not.toContain('<w:u ')
    expect(out.look).toEqual([['there', '-', '-']])
  })

  // The same document must come of it whether the link is taken off where it was made (the run of the file is still
  // the one without the link) or in a copy that read the saved file (which has only the link's colour and underline).
  const HL = '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
  for (const hyperlink of [true, false]) {
    test(`made here, comes off as it does from the saved file (${hyperlink ? 'with' : 'without'} a Hyperlink style)`, async () => {
      const sheet = hyperlink ? styles : styles.replace(HL, '')
      const file = (inner: string) => bareDocx(`<w:p>${inner}</w:p>`, { rels, styles: sheet })
      const ways = [
        { name: 'on plain text', rPr: '' },
        { name: "on text of the author's colour", rPr: '<w:color w:val="C00000"/>' },
        { name: "on text of the author's underline", rPr: '<w:u w:val="double"/>' },
        { name: 'on text coloured here', rPr: '', colour: '#c00000' },
        { name: 'on bold text', rPr: '<w:b/>' },
        { name: 'as its own address', rPr: '<w:color w:val="C00000"/>', at: 4 },
      ]
      for (const way of ways) {
        const x = await open(await file(r('word', way.rPr)))
        x.ed.input.sel = () => x.sel()
        if (way.colour) x.ed.setColor(way.colour)
        await x.settle()
        const sel = () => (way.at === undefined ? x.sel() : x.sel(way.at, way.at))
        await x.ed.setLink('example.com', sel())
        await x.settle()
        const made = (await x.client.call('save')) as Blob
        await x.saved()

        const again = await open(made)
        const linked = way.at === undefined ? [0, undefined] : [way.at, undefined]
        await x.ed.setLink(null, x.sel(...linked))
        await again.ed.setLink(null, again.sel(...linked))
        const here = await x.saved()
        const there = await again.saved()
        expect([way.name, here.look]).toEqual([way.name, there.look])
        expect([way.name, here.xml]).toEqual([way.name, there.xml])
        expect([way.name, here.look.map((l) => l.slice(1))]).toEqual([way.name, way.at === undefined ? [['-', '-']] : [['#c00000', '-'], ['-', '-']]])
        expect(here.xml).not.toContain('auto')
        expect(here.xml).not.toContain('none')
      }
    })
  }

  test('recoloured since it was made keeps the new colour', async () => {
    const x = await open(await doc(link(r('word', BLUE))))
    x.ed.input.sel = () => x.sel()
    x.ed.setColor('#c00000')
    await x.settle()
    await x.ed.setLink(null, x.sel())
    const out = await x.saved()
    expect(out.look).toEqual([['word', '#c00000', 'single']])
  })

  test('off part of it, leaves the rest a link', async () => {
    for (const rPr of [BLUE, STYLE]) {
      const x = await open(await doc(link(r('onetwo', rPr))))
      await x.ed.setLink(null, x.sel(0, 3))
      const out = await x.saved()
      expect(out.look).toEqual([['one', '-', '-'], ['two', '#0563c1', 'single']])
      expect(out.xml.indexOf('>one<')).toBeLessThan(out.xml.indexOf('<w:hyperlink'))
      expect(out.xml).toContain(`<w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">two</w:t>`)
    }
  })
})
