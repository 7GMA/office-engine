/** Shift+F5 on a hidden slide with none shown after it (#883) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const COUNT = 5
/** the sample's five slides, each with its number for a text; these of them hidden */
const deck = (...hidden: number[]) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  for (let n = 1; n <= COUNT; n++) {
    const path = `ppt/slides/slide${n}.xml`
    const xml = strFromU8(z[path])
    const box = `<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="N"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="6000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="4000"/><a:t>This is slide ${n}</a:t></a:r></a:p></p:txBody></p:sp>`
    z[path] = strToU8((xml.slice(0, xml.indexOf('<p:grpSpPr')) + box + xml.slice(xml.indexOf('</p:spTree>'))).replace('<p:sld ', `<p:sld ${hidden.includes(n) ? 'show="0" ' : ''}`))
  }
  return Buffer.from(zipSync(z))
}
const open = async (hidden: number[], editable = true) => {
  const v = await viewer({ src: 'gen/hidden.pptx', editable }, { viewport: { width: 1400, height: 800 }, setup: (v) => v.page.route('**/gen/hidden.pptx', (r) => r.fulfill({ body: deck(...hidden) })) })
  await v.page.locator('.de-thumb').first().waitFor()
  return v
}
/** goes to slide `n` by its thumbnail */
const goTo = async (v: Viewer, n: number) => {
  await v.page.locator('.de-thumb').nth(n - 1).click()
  await v.page.waitForFunction((t) => document.querySelector('.de-bar')?.textContent?.includes(t), `Slide ${n} of ${COUNT}`)
}
/** what the show has on the screen, and its counter ('' on a slide that is not counted) */
const shown = async (v: Viewer) => {
  await v.page.locator('.de-present .de-slide-inner').waitFor()
  return [/slide \d/.exec(await v.page.locator('.de-present .de-slide-inner').innerText())?.[0], (await v.page.locator('.de-present-n').allInnerTexts()).join('')]
}
const press = async (v: Viewer, key: string) => {
  await v.page.keyboard.press(key)
  await v.page.waitForTimeout(150)
}

test('the show starts at the hidden slide, goes back to the last one shown, and on to the end', async () => {
  const v = await open([4, 5])
  await goTo(v, 5)
  await press(v, 'Shift+F5')
  expect(await shown(v)).toEqual(['slide 5', ''])
  // (in full colour: pale is how the editor marks it)
  expect(await v.page.locator('.de-present .de-slide').evaluate((e) => getComputedStyle(e).opacity)).toBe('1')
  await press(v, 'ArrowLeft')
  expect(await shown(v)).toEqual(['slide 3', '3 / 3'])
  await press(v, 'Escape')
  await v.page.locator('.de-present').waitFor({ state: 'detached' })
  await goTo(v, 4)
  await press(v, 'Shift+F5')
  expect(await shown(v)).toEqual(['slide 4', ''])
  await press(v, 'ArrowRight')
  await v.page.locator('.de-present-end').waitFor()
  expect(v.errors).toEqual([])
})

test('from the beginning, and from a hidden slide with one shown after it: the first shown, as before', async () => {
  const v = await open([1, 3])
  await goTo(v, 3)
  await press(v, 'Shift+F5')
  expect(await shown(v)).toEqual(['slide 4', '2 / 3'])
  await press(v, 'Escape')
  await v.page.locator('.de-present').waitFor({ state: 'detached' })
  await press(v, 'F5')
  expect(await shown(v)).toEqual(['slide 2', '1 / 3'])
  expect(v.errors).toEqual([])
})
