/** A deck of one slide after a deletion (#1387). */
import { expect, test } from 'bun:test'
import { newFile } from '../src/core/blank'
import { Engine } from '../src/core/worker/engine'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

async function twoSlides() {
  const engine = new Engine(() => {})
  await engine.open(await newFile('pptx'), { name: 'a.pptx' })
  await engine.call('pptx.slides', [{ op: 'add', after: 0 }])
  return Buffer.from(await ((await engine.call('save', [])) as Blob).arrayBuffer())
}

const open = async (file: Buffer, name: string, params: Record<string, boolean> = { editable: true }) => {
  const v = await viewer({ src: `gen/${name}.pptx`, onSave: true, ...params }, { setup: (v) => v.page.route(`**/gen/${name}.pptx`, (r) => r.fulfill({ body: file })), wait: false })
  await v.page.locator('.de-slide-inner').first().waitFor()
  return v
}
const slides = (v: Viewer, n: number) => v.page.waitForFunction((n) => document.querySelector('.de-bar')?.textContent?.includes(` of ${n}`), n)

for (const how of ['key', 'menu', 'toolbar'] as const) {
  test(`Undo by the key brings back the second slide deleted by the ${how}`, async () => {
    const v = await open(await twoSlides(), 'two')
    await v.page.locator('.de-thumb').nth(1).waitFor()
    await v.page.locator('.de-thumb').nth(1).click()
    await slides(v, 2)
    if (how === 'key') await v.page.keyboard.press('Delete')
    else if (how === 'menu') {
      await v.page.locator('.de-thumb').nth(1).click({ button: 'right' })
      await v.page.getByRole('menuitem', { name: 'Delete slide' }).click()
    } else await v.pick('Slide', 'Delete slide')
    await slides(v, 1)
    expect(await v.page.locator('.de-thumb').count()).toBe(0)
    await v.page.keyboard.press('ControlOrMeta+z')
    await slides(v, 2)
    expect(v.errors).toEqual([])
  })
}

