/** Insert link: what is typed without a scheme (#407) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer } from './harness'

useBrowser()

test('the link dialog: a mail address, a host with a port, a file and a place in the document (#407)', async () => {
  const body = ['mail', 'port', 'file', 'goto'].map((t) => para(`${t} here`)).join('') + para('filler\n'.repeat(120)) + '<w:p><w:bookmarkStart w:id="0" w:name="top"/><w:r><w:t>The target</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>'
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const input = v.page.locator('.de-dialog input')
  const link = async (text: string, url: string) => {
    await v.selectText(text)
    await v.page.keyboard.press('ControlOrMeta+k')
    await input.fill(url)
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
  }
  await link('mail', 'name@example.org')
  await link('port', 'localhost:3000')
  await link('file', 'docs/plan.docx')
  await link('goto', '#top')
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.slice(0, 4).map((p) => runsOf(p).find((r) => r.href)?.href)).toEqual(['mailto:name@example.org', 'https://localhost:3000', 'docs/plan.docx', '#top'])
  // the dialog opens with the address it has; one that is refused says so
  await link('file', 'C:\\docs\\plan.docx')
  expect(await v.toast()).toContain('cannot be used')
  await v.selectText('mail')
  await v.page.keyboard.press('ControlOrMeta+k')
  expect(await input.inputValue()).toBe('mailto:name@example.org')
  await v.page.keyboard.press('Escape')
  // reading: the place is gone to in the document
  await v.barButton('View').click()
  await v.page.locator('a[data-anchor="top"]').click()
  await v.page.waitForFunction(() => {
    const el = [...document.querySelectorAll('.de-page-inner p, .de-page-inner div')].find((e) => e.textContent === 'The target')
    const y = el?.getBoundingClientRect().top ?? -1
    return y > 0 && y < innerHeight
  }, null, { timeout: 10_000 })
  expect(v.errors).toEqual([])
})
