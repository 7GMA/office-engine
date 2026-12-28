/** Bold, italic, underline on a selection that has them in part (#342) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer } from './harness'

useBrowser()

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}

test('a paragraph that starts bold, selected: the shortcut and the button make all of it bold, then none (#342)', async () => {
  const run = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const v = await serve(`<w:p>${run('BoldPart ', '<w:b/>')}${run('plainpart')}</w:p>`)
  const pressed = (label: string) => v.btn(label).getAttribute('aria-pressed')
  const weights = () => v.page.locator('.de-page-inner [data-pa] span').evaluateAll((all) => [...new Set(all.filter((e) => e.childElementCount === 0 && e.textContent!.trim()).map((e) => getComputedStyle(e).fontWeight))])
  await v.selectText('plainpart', 'start')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.waitForTimeout(150)
  expect(await pressed('Bold')).toBe('false')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForTimeout(150)
  expect(await weights()).toEqual(['700'])
  expect(await pressed('Bold')).toBe('true')
  const saved = (await docxParas((await v.save()).bytes))[0]
  expect(runsOf(saved).map((r) => !!r.s.b)).not.toContain(false)
  await v.btn('Bold').click()
  await v.page.waitForTimeout(150)
  expect(await weights()).toEqual(['400'])
  // the other two shortcuts
  await v.selectText('BoldPart')
  await v.page.keyboard.press('ControlOrMeta+i')
  await v.page.keyboard.press('ControlOrMeta+u')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.waitForTimeout(150)
  expect([await pressed('Italic'), await pressed('Underline')]).toEqual(['false', 'false'])
  await v.btn('Italic').click()
  await v.btn('Underline').click()
  await v.page.waitForTimeout(150)
  expect([await pressed('Italic'), await pressed('Underline')]).toEqual(['true', 'true'])
  expect(v.errors).toEqual([])
})
