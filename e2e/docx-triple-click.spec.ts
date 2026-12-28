/** A paragraph command after a triple click, or Shift+↓: the paragraph selected, not the next one */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const serve = async (body: string, params = {}, parts = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}
const triple = (v: Viewer, text: string) => v.page.locator('.de-page-inner [data-pa]', { hasText: text }).first().click({ clickCount: 3, position: { x: 12, y: 8 } })

test('after a triple click, or Shift+↓, a paragraph command changes that paragraph alone (#341)', async () => {
  const v = await serve(para('Alpha one') + para('Bravo two') + para('Charlie three') + table([['cell a', 'cell b']]) + para(''))
  const aligned = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner [data-pa]')].map((e) => getComputedStyle(e).textAlign === 'center'))
  await triple(v, 'Alpha one')
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  expect(await aligned()).toEqual([true, false, false, false, false, false])
  await v.selectText('Bravo two', 'start')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.btn('Bulleted list').click()
  await v.page.waitForTimeout(200)
  // one in a cell
  await triple(v, 'cell a')
  await v.page.waitForTimeout(150)
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  expect(await aligned()).toEqual([true, false, false, true, false, false])
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.filter((p) => p.marker).map(paraText)).toEqual(['Bravo two'])
  expect(v.errors).toEqual([])
})

test('select all and Center: the empty last paragraph too (#341)', async () => {
  const v = await serve(para('One') + para('Two') + para(''))
  await v.selectText('One', 'start')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  expect((await docxParas((await v.save()).bytes)).map((p) => p.ps.align)).toEqual(['center', 'center', 'center'])
  expect(v.errors).toEqual([])
})
