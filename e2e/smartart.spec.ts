import { describe, expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { buildDeck } from '../test/pptx-delete-deck'
import { deck, docx, drawing, inline, node } from '../test/smartart-builder'
import { openFile, useBrowser, viewer } from './harness'

useBrowser()

/** two shapes side by side that fill the frame's middle */
const two = drawing(node('Plan', 0) + node('Ship', 476250))

async function serve(name: string, blob: Blob, params: Record<string, boolean> = {}) {
  const body = Buffer.from(await blob.arrayBuffer())
  return viewer({ src: `gen/${name}`, ...params }, { setup: (v) => v.ctx.route(`**/gen/${name}`, (r) => r.fulfill({ body })) })
}

describe('SmartArt from its saved drawing', () => {
  test('a slide: one object, selected by a click on any of it, resized as one and saved', async () => {
    const v = await serve('smartart.pptx', await buildDeck(deck([{ drawing: two }])), { editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    const slide = v.page.locator('.de-slide-frame').first()
    const dgm = slide.locator('.de-dgm')
    expect(await dgm.innerText()).toContain('Plan')
    const frame = (await dgm.boundingBox())!
    const shape = (await dgm.getByText('Ship').boundingBox())!
    expect(shape.x).toBeGreaterThan(frame.x + frame.width / 3)
    expect(shape.x + shape.width).toBeLessThan(frame.x + frame.width)
    // a click on the text of a shape selects the frame; nothing is edited
    await dgm.getByText('Ship').click()
    const sel = slide.locator('.de-shape-sel')
    const outline = (await sel.boundingBox())!
    expect(Math.abs(outline.width - frame.width)).toBeLessThan(4)
    expect(await v.page.locator('.de-txt-edit').count()).toBe(0)
    // the right edge dragged to half the width: what it holds is half the size
    const east = { x: frame.x + frame.width, y: frame.y + frame.height / 2 }
    await v.page.mouse.move(east.x, east.y)
    await v.page.mouse.down()
    await v.page.mouse.move(east.x - frame.width / 2, east.y, { steps: 5 })
    await v.page.mouse.up()
    await v.page.waitForFunction((w) => document.querySelector('.de-slide-frame .de-dgm')!.getBoundingClientRect().width < w, frame.width * 0.6)
    const small = (await dgm.getByText('Ship').boundingBox())!
    expect(small.width / shape.width).toBeCloseTo(0.5, 1)
    const { engine } = await openFile((await v.save()).bytes)
    const model: any = await engine.call('pptx.slide', [0])
    expect(model.els.find((e: any) => e.t === 'diagram').box.w).toBeLessThan(model.els.find((e: any) => e.t === 'diagram').w * 0.6)
    expect(v.errors).toEqual([])
  })

  test('a document: drawn in its place, and typing beside it keeps it', async () => {
    const v = await serve('smartart.docx', await docx('<w:p><w:r><w:t>before</w:t></w:r></w:p>' + inline('rDm') + '<w:p><w:r><w:t>after</w:t></w:r></w:p>', two), { editable: true, onSave: true })
    const dgm = v.page.locator('.de-page .de-ddgm').first()
    await dgm.waitFor()
    expect(await dgm.innerText()).toContain('Plan')
    const box = (await dgm.boundingBox())!
    const shape = (await dgm.getByText('Ship').boundingBox())!
    expect(shape.x).toBeGreaterThan(box.x + box.width / 3)
    expect(shape.x + shape.width).toBeLessThanOrEqual(box.x + box.width + 1)
    const last = v.page.locator('.de-page').getByText('after')
    const word = (await last.boundingBox())!
    await last.click({ position: { x: word.width - 1, y: word.height / 2 } })
    await v.page.keyboard.type(' all')
    await v.page.waitForTimeout(500)
    expect(await dgm.innerText()).toContain('Plan')
    const bytes = (await v.save()).bytes
    const xml = strFromU8(unzipSync(bytes)['word/document.xml'])
    expect(xml).toContain('after all')
    expect(xml).toContain('r:dm="rDm"')
    expect(v.errors).toEqual([])
  })
})
