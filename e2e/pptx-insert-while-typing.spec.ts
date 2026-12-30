/** A shape put in while a text is being edited is what the next keys are for; the text is written before it (#1339) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const sp = (id: number, x: number, text: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${e(x)}" y="${e(60)}"/><a:ext cx="${e(300)}" cy="${e(80)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
async function open() {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + sp(10, 60, 'Questions') + sp(11, 500, 'Other') + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/ins.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/ins.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-slide-frame [data-top="10"]').first().waitFor()
  return v
}
/** the caret at the end of the text of the first box, and more typed there */
async function edit(v: Viewer, more = ' and answers') {
  await v.page.locator('.de-slide-frame [data-top="10"]').getByText('Questions').first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('End')
  await v.page.keyboard.type(more)
}
/** the texts of the shapes of slide 1, in the order they lie in */
const texts = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').evaluateAll((els) => els.map((el) => (el.querySelector('.de-txt')?.textContent ?? '').replace(/\u200B/g, '')))
const until = (v: Viewer, want: string[]) =>
  v.page
    .waitForFunction((want) => JSON.stringify([...document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]')].map((el) => (el.querySelector('.de-txt')?.textContent ?? '').replace(/\u200B/g, ''))) === want, JSON.stringify(want), { timeout: 5000 })
    .catch(async () => expect(await texts(v)).toEqual(want))

test('a rectangle or a diamond put in while typing takes the text that follows, and Delete', async () => {
  const v = await open()
  for (const name of ['Rectangle', 'Diamond']) {
    await edit(v, name === 'Diamond' ? '!' : ' and answers')
    const old = name === 'Diamond' ? 'Questions and answers!' : 'Questions and answers'
    await v.pick('Insert', name)
    await until(v, [old, 'Other', ''])
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
    await v.page.keyboard.type('Our plan')
    await until(v, [old, 'Other', 'Our plan'])
    // (the space did not scroll)
    expect(await v.page.locator('.de-slide-frame[data-slide="1"]').first().evaluate((el) => el.getBoundingClientRect().top)).toBeGreaterThan(0)
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Delete')
    await until(v, [old, 'Other'])
  }
  expect(v.errors).toEqual([])
})

test('Delete right after it removes the new shape; Undo takes back the shape, then what was typed before', async () => {
  const v = await open()
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await until(v, ['Questions and answers', 'Other', ''])
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.keyboard.press('Delete')
  await until(v, ['Questions and answers', 'Other'])
  for (const want of [['Questions and answers', 'Other', ''], ['Questions and answers', 'Other'], ['Questions', 'Other']]) {
    await v.page.keyboard.press('ControlOrMeta+z')
    await until(v, want)
  }
  expect(v.errors).toEqual([])
})

test('what is typed while the new shape is on its way is for that one: its text, or in place of the sample of a text box', async () => {
  for (const name of ['Rectangle', 'Text box']) {
    const v = await open()
    await edit(v)
    // (the menu's click and the keys in one task: no answer of the worker can come between them)
    await v.page.locator('button[aria-label^="Insert"]').first().click()
    const item = v.option(name)
    await item.waitFor()
    await item.evaluate(async (el: HTMLElement) => {
      el.click()
      for (let i = 0; i < 20; i++) await Promise.resolve()
      const field = document.querySelector<HTMLTextAreaElement>('.de-shape-type')
      if (!field) throw new Error('no field for the keys')
      // (Delete does not take the box that was edited)
      field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', code: 'Delete', bubbles: true, cancelable: true }))
      for (const ch of 'Our') {
        Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(field, ch)
        field.dispatchEvent(new InputEvent('input', { bubbles: true, data: ch, inputType: 'insertText' }))
      }
    })
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type(' plan')
    await until(v, ['Questions and answers', 'Other', 'Our plan'])
    await v.page.keyboard.press('Escape')
    const { engine } = await openFile((await v.save()).bytes)
    const model = (await engine.call('pptx.slide', [0])) as { els: { text?: { paras: { runs: { text: string }[] }[] } }[] }
    expect(model.els.map((x) => x.text?.paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n'))).toEqual(['Questions and answers', 'Other', 'Our plan'])
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})
