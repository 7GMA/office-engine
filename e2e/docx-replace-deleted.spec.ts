/** Find and Replace in a document with tracked changes (#743) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const open = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}
const count = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text)
const press = (v: Viewer, text: string) => v.page.locator('.de-find').getByText(text, { exact: true }).click()
const find = async (v: Viewer, q: string, by: string) => {
  await v.page.locator('.de-page [data-pa]').first().click()
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.getByLabel('Find', { exact: true }).fill(q)
  await v.btn('Replace').click()
  await v.page.getByLabel('Replace with').fill(by)
}
const paras = (v: Viewer) => v.page.locator('.de-page-inner [data-pa]').allInnerTexts()

const REDLINED = `<w:p>${run('Penalty: ')}<w:del w:id="1" w:author="Alice"><w:r><w:delText>five dollars a day</w:delText></w:r></w:del><w:ins w:id="2" w:author="Alice">${run('as the law says')}</w:ins></w:p><w:p>${run('Price: 10 dollars')}</w:p>`

test('All replaces what the text still holds, not what is deleted (#743)', async () => {
  const v = await open(REDLINED)
  await find(v, 'dollars', 'euros')
  await count(v, '1 / 1')
  await press(v, 'All')
  await count(v, '0 / 0')
  expect(await paras(v)).toEqual(['Penalty: five dollars a dayas the law says', 'Price: 10 euros'])
  expect(v.errors).toEqual([])
})

test('a document only read: what the page shows as deleted is found (#743)', async () => {
  const v = await open(REDLINED, { editable: false })
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.getByLabel('Find', { exact: true }).fill('dollars')
  await count(v, '1 / 2')
})

test('suggesting: Replace pressed twice replaces the two matches (#743)', async () => {
  const v = await open(`<w:p>${run('Alice pays and Alice signs')}</w:p>`)
  await v.btn('Track changes').click()
  await find(v, 'Alice', 'Bob')
  await count(v, '1 / 2')
  await press(v, 'Replace')
  await count(v, '1 / 1')
  await press(v, 'Replace')
  await count(v, '0 / 0')
  expect(await paras(v)).toEqual(['AliceBob pays and AliceBob signs'])
  expect(v.errors).toEqual([])
})
