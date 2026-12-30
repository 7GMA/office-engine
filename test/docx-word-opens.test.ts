/** What an edit saves is a file Word opens without a question: tracked changes and content controls (#1213 #1214 #1258 #1259 #1333 #1386). */
import { afterEach, describe, expect, test } from 'bun:test'
import { opBackspace, opInsert, opInsertRuns } from '../src/react/edit/input'
import type { RRun } from '../src/react/edit/rich'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { PNG } from './docx-tracks-only'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, zipOf } from './odt-check'

afterEach(closeAll)

const r = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const P = (x: string) => `<w:p>${x}</w:p>`
const BY = 'w:author="Ann" w:date="2026-11-01T10:00:00Z"'
const load = async (body: string, parts?: DocxParts) => open(await bareDocx(body, parts), {}, 'test.docx')
/** the body as it is saved, checked */
async function saved(d: Doc): Promise<string> {
  await d.settle()
  const xml = await (await zipOf(await d.client.call('save'))).text('word/document.xml')
  const body = xml.replace(/^[^]*<w:body>|<w:sectPr[^]*$/g, '')
  expect(problems(body)).toEqual([])
  return body.replace(/ xml:space="preserve"| w:(id|author|date)="[^"]*"| w16du:dateUtc="[^"]*"/g, '')
}

describe('the parts of a content control keep the order of the schema (#1386)', () => {
  test('the properties of its end mark stay before its content', async () => {
    const d = await load(P(`<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtEndPr/><w:sdtContent>${r('a')}</w:sdtContent></w:sdt>`))
    opInsert(d.ed, d.select('a', 1), 'b')
    expect(await saved(d)).toContain('</w:sdtPr><w:sdtEndPr/><w:sdtContent><w:r><w:t>ab</w:t></w:r></w:sdtContent></w:sdt>')
  })
})

describe('where moved text was, its text stays w:t (#1259)', () => {
  const moved = () => load(P(`<w:moveFrom w:id="5" ${BY}>${r('moved away')}</w:moveFrom>`) + P(`<w:moveTo w:id="6" ${BY}>${r('moved away')}</w:moveTo>`))
  test('typed in', async () => {
    const d = await moved()
    opInsert(d.ed, d.select('moved', 2), 'x')
    const body = await saved(d)
    expect(body).not.toContain('delText')
    expect(body).toContain('<w:moveFrom><w:r><w:t>mo</w:t></w:r></w:moveFrom>')
  })
  test('formatted', async () => {
    const d = await moved()
    d.select('moved')
    d.ed.toggle('i')
    const body = await saved(d)
    expect(body).not.toContain('delText')
    expect(body).toMatch(/<w:moveFrom><w:r><w:rPr><w:i\/>.*?<w:t>moved away<\/w:t>/)
  })
  test('the instruction of a field there stays w:instrText, and what is deleted there says so', async () => {
    const chr = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`
    const field = `${chr('begin')}<w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>${chr('separate')}${r('2026')}${chr('end')}`
    const d = await load(P(`<w:moveFrom w:id="5" ${BY}>${r('on ')}${field}</w:moveFrom><w:del w:id="7" ${BY}><w:r><w:delText>gone</w:delText></w:r></w:del>${r(' here')}`))
    d.select('on', 1)
    opInsert(d.ed, d.ed.input.lastSel!, 'x')
    const body = await saved(d)
    expect(body).toContain('<w:instrText> DATE </w:instrText>')
    expect(body).toContain('<w:delText>gone</w:delText>')
  })
})

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const notePart = (kind: 'footnote' | 'endnote', text: string) =>
  wordPart(`${kind}s`, `<w:${kind} w:type="separator" w:id="-1">${P('<w:r><w:separator/></w:r>')}</w:${kind}><w:${kind} w:id="1">${P(`<w:r><w:${kind}Ref/></w:r>` + r(text))}</w:${kind}>`)
const NOTES: DocxParts = {
  files: { 'word/footnotes.xml': notePart('footnote', 'Foot.'), 'word/endnotes.xml': notePart('endnote', 'End.') },
  rels: `<Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdE" Type="${REL}/endnotes" Target="endnotes.xml"/>`,
  types: ['footnotes', 'endnotes'].map((k) => `<Override PartName="/word/${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
}
const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const OBJECTS: Record<string, string> = {
  'two notes': '<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>',
  'an equation': '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1</m:t></m:r></m:oMath>',
  'a reference field': `${chr('begin')}<w:r><w:instrText xml:space="preserve"> REF x </w:instrText></w:r>${chr('separate')}${r('one')}${chr('end')}`,
}

describe('notes, pictures, equations and fields are tracked as text is (#1258)', () => {
  for (const [name, object] of Object.entries(OBJECTS)) {
    const make = async () => {
      const d = await load(P(r('This sentence has ') + object + r(' in it.')) + P(r('Next.')), NOTES)
      d.ed.setTracking(true)
      return d
    }
    test(`${name}: deleted, they are struck out, and Reject all brings them back`, async () => {
      const d = await make()
      const was = await saved(d)
      d.select('This')
      opInsert(d.ed, d.ed.input.lastSel!, '')
      const struck = await saved(d)
      // (all of it is in the deletion)
      expect(struck.split('<w:p>')[1].replace(/<w:del>.*?<\/w:del>/g, '')).not.toMatch(/footnoteReference|oMath|fldChar|<w:t>/)
      d.ed.review(false, true)
      expect(await saved(d)).toBe(was)
    })
    test(`${name}: deleted and accepted, they are gone`, async () => {
      const d = await make()
      d.select('This')
      opInsert(d.ed, d.ed.input.lastSel!, '')
      d.ed.review(true, true)
      expect(await saved(d)).not.toMatch(/footnoteReference|endnoteReference|oMath|fldChar/)
    })
  }

  test('the text of a note struck out stays in the file', async () => {
    const d = await load(P(r('a') + OBJECTS['two notes']), NOTES)
    d.ed.setTracking(true)
    d.select('a')
    opInsert(d.ed, d.ed.input.lastSel!, '')
    await d.settle()
    const zip = await zipOf(await d.client.call('save'))
    expect(await zip.text('word/footnotes.xml')).toContain('Foot.')
    expect(await zip.text('word/endnotes.xml')).toContain('End.')
  })

  const picture = async (d: Doc, at: number) => {
    const added = await d.client.call('docx.image', PNG.slice().buffer, 'png')
    const sel = d.select('Text', at)
    opInsertRuns(d.ed, sel, [[{ t: 'img', target: added.path, rid: added.rid, w: 20, h: 20 } as RRun]], { label: 'image' })
  }
  test('a picture put in is marked as inserted, and Reject all takes it out', async () => {
    const d = await load(P(r('Text')))
    d.ed.setTracking(true)
    await picture(d, 4)
    expect(await saved(d)).toMatch(/<w:ins><w:r><w:drawing>/)
    d.ed.review(false, true)
    expect(await saved(d)).not.toContain('drawing')
  })
  test('a picture one put in and deletes again goes at once', async () => {
    const d = await load(P(r('Text')))
    d.ed.setTracking(true)
    await picture(d, 4)
    opBackspace(d.ed, d.select('Text', 5))
    expect(await saved(d)).not.toMatch(/drawing|w:del|w:ins/)
  })
})
