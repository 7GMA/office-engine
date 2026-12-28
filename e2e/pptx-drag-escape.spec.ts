/** Escape while a shape is dragged or resized puts it back (#880) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** the sample's first slide with one box in place of its own shapes, px of the slide */
const BOX = { x: 96, y: 288, w: 288, h: 144 }
const file = (() => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const e = (px: number) => px * 9525
  const box =
    `<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${e(BOX.x)}" y="${e(BOX.y)}"/><a:ext cx="${e(BOX.w)}" cy="${e(BOX.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Box</a:t></a:r></a:p></p:txBody></p:sp>'
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + box + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
})()

const open = async () => {
  const v = await viewer({ src: 'gen/drag.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/drag.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const shape = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]')
const place = async (v: Viewer) => (await shape(v).boundingBox())!
/** the box of the shape in the saved file */
const saved = async (v: Viewer) => {
  const { engine } = await openFile((await v.save()).bytes)
  const m = (await engine.call('pptx.slide', [0])) as { els: { top?: number; box: { x: number; y: number; w: number; h: number } }[] }
  const { x, y, w, h } = m.els.find((e) => e.top === 2)!.box
  return { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h) }
}
/** presses at the middle of `at` and moves by 120, 80; the button is still down */
const drag = async (v: Viewer, at: { x: number; y: number; width: number; height: number }) => {
  const [x, y] = [at.x + at.width / 2, at.y + at.height / 2]
  await v.page.mouse.move(x, y)
  await v.page.mouse.down()
  await v.page.mouse.move(x + 60, y + 40)
  await v.page.mouse.move(x + 120, y + 80)
}

test('Escape during a move or a resize puts the shape back, still selected, and nothing is written', async () => {
  const v = await open()
  const was = await place(v)
  await drag(v, was)
  await v.page.waitForFunction((x) => document.querySelector('.de-shape-sel')!.getBoundingClientRect().x > x + 100, was.x)
  await v.page.keyboard.press('Escape')
  // (on with the button down: the shape stays where it is)
  await v.page.mouse.move(was.x + 300, was.y + 200)
  await v.page.mouse.up()
  const sel = v.page.locator('.de-shape-sel')
  expect((await sel.boundingBox())!.x).toBeCloseTo(was.x, 0)
  expect(await v.page.locator('.de-txt-edit').count()).toBe(0)

  await drag(v, (await v.page.locator('.de-h-se').boundingBox())!)
  await v.page.waitForFunction((w) => document.querySelector('.de-shape-sel')!.getBoundingClientRect().width > w + 100, was.width)
  // (with Shift, which keeps the proportions of a resize)
  await v.page.keyboard.press('Shift+Escape')
  await v.page.mouse.up()
  expect((await sel.boundingBox())!.width).toBeCloseTo(was.width, 0)
  expect(await v.btn('Undo').isDisabled()).toBe(true)

  // the next drag is one as ever, the next Escape lets the selection go
  await drag(v, await place(v))
  await v.page.mouse.up()
  await v.page.waitForFunction((x) => document.querySelector('[data-slide="1"] [data-top="2"]')!.getBoundingClientRect().x > x + 100, was.x)
  await v.page.keyboard.press('Escape')
  await sel.waitFor({ state: 'detached' })
  await v.btn('Undo').click()
  await v.page.waitForFunction((x) => Math.abs(document.querySelector('[data-slide="1"] [data-top="2"]')!.getBoundingClientRect().x - x) < 1, was.x)
  expect(await saved(v)).toEqual(BOX)
  expect(v.errors).toEqual([])
})

test('Escape on a pressed handle leaves a text being edited open, and the page around the viewer does not hear it', async () => {
  const v = await open()
  await shape(v).click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.evaluate(() => document.addEventListener('keydown', (e) => ((window as any).heard = e.key)))
  await drag(v, (await v.page.locator('.de-h-se').boundingBox())!)
  await v.page.keyboard.press('Escape')
  await v.page.mouse.up()
  expect(await v.page.evaluate(() => (window as any).heard)).toBeUndefined()
  await v.page.keyboard.type('ed ')
  expect(await v.page.locator('.de-txt-edit').innerText()).toContain('ed ')
  expect(await saved(v)).toEqual(BOX)
  expect(v.errors).toEqual([])
})
