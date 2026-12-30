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
