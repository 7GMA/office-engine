/** The first line of a box is at its top whatever space its paragraph has before it, shown and while it is edited (#1353) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const box = (id: number, x: number, h: number, before: number, texts: string[], fit = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(40)}"/><a:ext cx="${emu(300)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr tIns="0" bIns="0">${fit}</a:bodyPr><a:lstStyle/>${texts.map((t) => `<a:p><a:pPr><a:spcBef><a:spcPts val="${before * 100}"/></a:spcBef></a:pPr><a:r><a:rPr lang="en-US" sz="1500"/><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`
const open = (shapes: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/space.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/space.pptx', (r) => r.fulfill({ body: file })) })
}
/** how far below the top of shape `id` the letters of each of its paragraphs begin, px of the slide */
const tops = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const box = el.getBoundingClientRect()
    return [...el.querySelectorAll('.de-txt > div')].map((p) => {
      const range = document.createRange()
      range.selectNodeContents(p)
      return Math.round((([...range.getClientRects()].find((r) => r.width) ?? p.getBoundingClientRect()).top - box.top) * (el.offsetHeight / box.height))
    })
  }, id)
const near = (got: number[], want: number[]) => {
  expect(got.length).toBe(want.length)
  got.forEach((x, i) => expect(Math.abs(x - want[i]), `${got} for ${want}`).toBeLessThan(2))
}

test('two boxes, 0 and 30 pt before each paragraph: the first lines are at one height, shown, edited and saved', async () => {
  const v = await open(box(10, 40, 200, 0, ['one', 'two']) + box(11, 400, 200, 30, ['one', 'two']))
  const [a, b] = await tops(v, 10)
  near(await tops(v, 11), [a, b + 40])
  // the same while it is edited; a line put in above it is the first one, and the one that was has its space
  await v.page.locator('.de-slide-frame [data-top="11"]').getByText('one').click()
  await v.page.locator('.de-txt-edit').waitFor()
  near(await tops(v, 11), [a, b + 40])
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('ArrowUp')
  await v.page.keyboard.type('new')
  near(await tops(v, 11), [a, b + 40, 2 * b - a + 80])
  // and taken out again
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Delete')
  near(await tops(v, 11), [a, b + 40])
  await v.page.keyboard.press('Escape')
  // (the file keeps what it says of the space)
  const { engine } = await openFile((await v.save()).bytes)
  const slide = (await engine.call('pptx.slide', [0])) as { els: { top?: number; text?: { paras: { spcBef: number }[] } }[] }
  expect(slide.els.find((e) => e.top === 11)!.text!.paras.map((p) => p.spcBef)).toEqual([40, 40])
  expect(v.errors).toEqual([])
})

test('typed in: a box that grows with its text gets its height without that space, and one that shrinks it does not shrink for it', async () => {
  const v = await open(box(10, 40, 24, 30, ['one'], '<a:spAutoFit/>') + box(11, 400, 50, 30, ['one'], '<a:normAutofit/>'))
  for (const id of [10, 11]) {
    await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' more')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  }
  const { engine } = await openFile((await v.save()).bytes)
  const els = ((await engine.call('pptx.slide', [0])) as { els: { top?: number; box: { h: number }; text?: { fontScale?: number; paras: { runs: { text: string; sz: number }[] }[] } }[] }).els
  const [grows, shrinks] = [10, 11].map((id) => els.find((e) => e.top === id)!)
  expect(Math.abs(grows.box.h - 24)).toBeLessThan(2)
  expect(shrinks.text!.paras[0].runs[0]).toMatchObject({ text: 'one more', sz: 15 })
  expect(v.errors).toEqual([])
})
