import { test } from 'bun:test'
import { opBackspace, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para, table } from './docx-builder'
import { open, zipOf } from './odt-check'

const r = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const P = (x: string) => `<w:p>${x}</w:p>`
const sdt = (pr: string, c: string) => `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${c}</w:sdtContent></w:sdt>`
const BY = 'w:author="Ann" w:date="2026-11-01T10:00:00Z"'
const body = async (d: any) => (await (await zipOf(await d.client.call('save'))).text('word/document.xml')).replace(/^.*<w:body>|<w:sectPr[^]*$/g, '')
const load = async (b: string) => open(await bareDocx(b), {}, 't.docx')

test('1386', async () => {
  const d = await load(P(`<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtEndPr/><w:sdtContent>${r('a')}</w:sdtContent></w:sdt>`))
  opInsert(d.ed, d.select('a', 1), 'b')
  console.log('1386', await body(d))
})
test('1259', async () => {
  const d = await load(P(`<w:moveFrom w:id="5" ${BY}>${r('moved')}</w:moveFrom>`) + P(`<w:moveTo w:id="6" ${BY}>${r('moved')}</w:moveTo>`))
  d.ed.toggle
  opInsert(d.ed, d.select('moved', 2), 'x')
  console.log('1259', await body(d))
})
test('1214', async () => {
  const d = await load(sdt('<w:id w:val="1"/><w:text/>', P(r('Family visit'))))
  opEnter(d.ed, d.select('Family', 12))
  await d.settle()
  opInsert(d.ed, d.ed.input.lastSel!, 'and a check-up')
  console.log('1214', await body(d))
})
const minutes = sdt('<w:id w:val="1"/>', P(r('Approve the plan.')) + P(r('Choose a date.')))
test('1333', async () => {
  const d = await load(P(r('Decision:')) + sdt('<w:id w:val="2"/>', P(r('The plan is approved.'))) + P(r('Agenda:')) + minutes + P(r('after')))
  opDeleteForward(d.ed, d.select('Decision', 9))
  await d.settle()
  opDeleteForward(d.ed, d.select('Agenda', 7))
  await d.settle()
  opBackspace(d.ed, d.select('after', 0))
  console.log('1333', await body(d))
})
