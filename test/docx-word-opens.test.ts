/** What an edit saves is a file Word opens without a question: tracked changes and content controls (#1213 #1214 #1258 #1259 #1333 #1386). */
import { afterEach, describe, expect, test } from 'bun:test'
import { opInsert } from '../src/react/edit/input'
import { bareDocx } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, zipOf } from './odt-check'

afterEach(closeAll)

const r = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const P = (x: string) => `<w:p>${x}</w:p>`
const BY = 'w:author="Ann" w:date="2026-11-01T10:00:00Z"'
const load = async (body: string) => open(await bareDocx(body), {}, 'test.docx')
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
