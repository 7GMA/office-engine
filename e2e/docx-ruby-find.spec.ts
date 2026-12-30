/** Find over a ruby in the page: what is marked, what is selected, what Replace leaves (#1165) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const ruby = (base: string, guide: string) => `<w:r><w:ruby><w:rubyPr><w:hps w:val="12"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt>${run(guide)}</w:rt><w:rubyBase>${run(base)}</w:rubyBase></w:ruby></w:r>`

test('the base and the guide of a ruby are found and marked, and Replace leaves them (#1165)', async () => {
  const body = `<w:p>${run('before ')}${ruby('BASE', 'guide')}${run(' after, BASE again')}</w:p>`
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true })
  await v.page.locator('.de-page rt').waitFor()
  await v.page.locator('.de-scroll').focus()
  await v.page.keyboard.press('ControlOrMeta+f')
  const field = v.page.locator('.de-find input[aria-label="Find"]')
  const marked = (name: string) => v.page.evaluate((name) => [...((CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get(name) ?? [])].map((r) => r.toString()), name)
  const guides = () => v.page.locator('.de-page rt[data-found]').count()

  // out of the text into the base, and only those letters are marked
  await field.fill('re BAS')
  await v.page.waitForTimeout(200)
  expect(await marked('de-find-cur')).toEqual(['re BAS'])
  await field.fill('AS')
  await v.page.waitForTimeout(200)
  expect([await marked('de-find-cur'), await marked('de-find')]).toEqual([['AS'], ['AS']])
  expect(await guides()).toBe(0)

  await field.fill('uid')
  await v.page.waitForTimeout(200)
  expect(await guides()).toBe(1)
  expect([await marked('de-find-cur'), await marked('de-find')]).toEqual([[], []])

  // gone to, the match selects the ruby
  await field.fill('ASE')
  await field.press('Enter')
  await v.page.waitForTimeout(300)
  await v.page.locator('.de-find').getByRole('button', { name: /replace/i }).first().click()
  await v.page.locator('.de-find input[aria-label="Replace with"]').fill('X')
  await v.page.locator('.de-find').getByRole('button', { name: 'All', exact: true }).click()
  await v.page.waitForTimeout(400)
  // (the word of the text is replaced, the base of the ruby is not)
  expect(await v.page.locator('.de-page .de-p').first().innerText()).toContain('BASE after, BX again')
  await v.page.getByText('1 match was not replaced').waitFor({ timeout: 5000 })
  expect(await v.page.locator('.de-page rt').getAttribute('data-guide')).toBe('guide')
  expect(v.errors).toEqual([])
})
