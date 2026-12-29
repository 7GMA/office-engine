/** Ctrl+M (a new slide) while a text of the slide is edited (#884) */
import { expect, test } from 'bun:test'
import { openFile, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
/** the caret in the text `text` of slide `n` */
const caretIn = async (v: Viewer, n: number, text: string) => {
  await v.page.locator(`.de-slide-frame[data-slide="${n}"]`).getByText(text).first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
}
const onSlide = (v: Viewer, n: number, of: number) => v.page.waitForFunction((t) => document.querySelector('.de-bar')?.textContent?.includes(t), `Slide ${n} of ${of}`)
/** the text of each slide of the saved file */
const saved = async (v: Viewer) => {
  const { engine, info } = await openFile((await v.save()).bytes)
  return Promise.all(info.pptx!.slides.map(async (s) => JSON.stringify(((await engine.call('pptx.slide', [s.index])) as { els: unknown[] }).els)))
}

test('Ctrl+M with the caret in a text adds a slide after that one, what was typed is kept, and undo takes the slide first', async () => {
  const v = await open()
  const count = (await openFile((await v.save()).bytes)).info.pptx!.count
  const title = await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first().innerText()
  await caretIn(v, 1, title.split('\n')[0])
  await v.page.keyboard.type('Typed ')
  await v.page.keyboard.press('Control+m')
  await onSlide(v, 2, count + 1)
  expect(await v.page.locator('.de-txt-edit').count()).toBe(0)
  const after = await saved(v)
  expect(after.length).toBe(count + 1)
  expect(after[0]).toContain('Typed ')
  // the keyboard is with the slides: the key again adds the next one
  await v.page.keyboard.press('Control+m')
  await onSlide(v, 3, count + 2)
  for (const n of [count + 1, count]) {
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction((t) => document.querySelector('.de-bar')?.textContent?.includes(t), ` of ${n}`)
  }
  const undone = await saved(v)
  expect(undone.length).toBe(count)
  expect(undone[0]).toContain('Typed ')
  expect(v.errors).toEqual([])
})

test('the same key with Alt or Shift is not taken, and M alone is a letter', async () => {
  const v = await open()
  const count = (await openFile((await v.save()).bytes)).info.pptx!.count
  const title = await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first().innerText()
  await caretIn(v, 1, title.split('\n')[0])
  await v.page.keyboard.press('Control+Shift+m')
  await v.page.keyboard.type('mmm')
  expect(await v.page.locator('.de-txt-edit').innerText()).toContain('mmm')
  // (the key of a comment)
  await v.page.keyboard.press('Control+Alt+m')
  await v.page.waitForTimeout(300)
  expect((await saved(v)).length).toBe(count)
  expect(v.errors).toEqual([])
})

test('in the last slide: the view goes to the new one, though a frame comes before it is drawn', async () => {
  const v = await open()
  const count = (await openFile((await v.save()).bytes)).info.pptx!.count
  await v.page.locator('.de-thumb').nth(count - 1).click()
  await onSlide(v, count, count)
  const last = v.page.locator(`.de-slide-frame[data-slide="${count}"] [data-sid]`).first()
  await last.click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.evaluate(() => {
    window.requestAnimationFrame = (f) => (queueMicrotask(() => f(performance.now())), 0)
  })
  await v.page.keyboard.press('Control+m')
  await onSlide(v, count + 1, count + 1)
  expect(v.errors).toEqual([])
})
