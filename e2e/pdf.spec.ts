import { beforeAll, describe, expect, test } from 'bun:test'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import type { ViewerState } from '../src'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'
import { longPdf } from '../test/pdf-builder'

useBrowser()

const LONG = 300
beforeAll(async () => {
  // (generated: large-* samples are not kept in the repository)
  if (!existsSync(`${SAMPLES}/large-pages.pdf`)) writeFileSync(`${SAMPLES}/large-pages.pdf`, await longPdf(LONG))
})

const state = (v: Viewer) => v.page.evaluate(() => window.__ctl.snapshot()) as Promise<ViewerState>
const until = (v: Viewer, check: string) => v.page.waitForFunction(`(() => { const s = window.__ctl.snapshot(); return ${check} })()`, null, { timeout: 15_000 })
const status = (v: Viewer) => v.page.locator('.de-bar .de-status').first().innerText()
const selection = (v: Viewer) => v.page.evaluate(() => getSelection()?.toString() ?? '')
/** the box of the run of text holding `text` on page `n` */
const run = async (v: Viewer, n: number, text: string) => (await v.page.locator(`.de-pdf-page[data-page="${n}"] .textLayer span`, { hasText: text }).first().boundingBox())!

async function drag(v: Viewer, from: { x: number; y: number }, to: { x: number; y: number }) {
  await v.page.mouse.move(from.x, from.y)
  await v.page.mouse.down()
  await v.page.mouse.move(to.x, to.y, { steps: 12 })
  await v.page.mouse.up()
}

describe('a PDF file', () => {
  test('is shown as it is: its pages drawn, its text over them, its link; view only', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: 1 })
    expect(await v.page.locator('.de-badge').innerText()).toBe('PDF')
    expect(await status(v)).toBe('Page 1 of 4')
    expect(await v.page.locator('.de-pdf-page[data-page="1"] canvas').count()).toBe(1)
    expect(await v.page.locator('.de-pdf-page[data-page="1"] .textLayer').innerText()).toContain('The quick brown fox jumps over the lazy dog.')
    const link = v.page.locator('.de-pdf-page[data-page="1"] .de-pdf-links a')
    expect(await link.getAttribute('href')).toBe('https://p10node.github.io/office-engine/')
    expect(await link.getAttribute('target')).toBe('_blank')
    expect(await link.getAttribute('rel')).toContain('noopener')
    // the link's box is where its text is drawn
    const a = (await link.boundingBox())!
    const t = await run(v, 1, 'p10node.github.io')
    expect(Math.abs(a.x - t.x)).toBeLessThan(4)
    expect(Math.abs(a.y + a.height / 2 - (t.y + t.height / 2))).toBeLessThan(6)
    // nothing to edit, comment on or save
    expect(await v.page.locator('.de-bar .de-mode', { hasText: 'Edit' }).count()).toBe(0)
    expect(await v.page.locator('[data-testid=de-comments-toggle]').count()).toBe(0)
    const s = await state(v)
    expect(s).toMatchObject({ kind: 'pdf', canEdit: false, editing: false, page: { current: 1, count: 4 } })
    expect(v.errors).toEqual([])
  })

  test('its text is selected with the mouse, across lines, and copied as text', async () => {
    const v = await viewer({ src: 'samples/sample.pdf' })
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    const fox = await run(v, 1, 'quick brown fox')
    await drag(v, { x: fox.x + 1, y: fox.y + fox.height / 2 }, { x: fox.x + fox.width * 0.45, y: fox.y + fox.height / 2 })
    expect(await selection(v)).toMatch(/^The quick brown fox/)
    // from the start of a line to a gap past the end of the next: the two lines, nothing past them
    // (a press on the selected text would drag it: the selection goes first)
    await v.page.evaluate(() => getSelection()?.removeAllRanges())
    const more = await run(v, 1, 'Read more on')
    await drag(v, { x: fox.x + 1, y: fox.y + fox.height / 2 }, { x: more.x + 700, y: more.y + more.height / 2 })
    const both = await selection(v)
    expect(both).toContain('The quick brown fox jumps over the lazy dog.')
    expect(both).toContain('Read more on')
    expect(both).not.toContain('office-engine\n')
    expect(both).not.toContain('Quarterly')
    await v.page.keyboard.press('ControlOrMeta+c')
    expect(await v.page.evaluate(() => navigator.clipboard.readText())).toContain('The quick brown fox jumps over the lazy dog.')
  })

  test('a selection runs from one page into the next, through the gap between them', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: 1 })
    await v.page.evaluate(() => window.__ctl.setZoom(0.5))
    await until(v, 's.zoom.effective === 0.5')
    await v.page.locator('.de-pdf-page[data-page="2"] .textLayer span').first().waitFor()
    const fox = await run(v, 1, 'quick brown fox')
    const p1 = (await v.page.locator('.de-pdf-page[data-page="1"]').boundingBox())!
    const rev = await run(v, 2, 'Revenue grew')
    // down through the gap below the first page, then onto the second page's text
    await v.page.mouse.move(fox.x + 1, fox.y + fox.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(fox.x + 40, p1.y + p1.height + 6, { steps: 10 })
    await v.page.mouse.move(rev.x + rev.width * 0.5, rev.y + rev.height / 2, { steps: 10 })
    await v.page.mouse.up()
    const text = await selection(v)
    expect(text).toMatch(/^The quick brown fox jumps over the lazy dog\./)
    expect(text).toContain('Quarterly numbers')
    expect(text).toContain('Revenue grew')
    expect(text).not.toContain('Pages and zoom')
  })

  test('pages are gone to, zoomed and kept in view; each page has its own size', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: 1 })
    await v.page.evaluate(() => window.__ctl.gotoPage(4))
    await until(v, 's.page.current === 4')
    expect(await status(v)).toBe('Page 4 of 4')
    const land = (await v.page.locator('.de-pdf-page[data-page="4"]').boundingBox())!
    const port = (await v.page.locator('.de-pdf-page[data-page="3"]').boundingBox())!
    expect(land.width).toBeGreaterThan(land.height)
    expect(port.height).toBeGreaterThan(port.width)
    expect(Math.abs(land.width - port.height)).toBeLessThan(2)
    // 100 %: a Letter page is 8.5 in, 816 px; 200 % twice that, its text with it
    await v.page.evaluate(() => window.__ctl.setZoom(1))
    await until(v, 's.zoom.effective === 1')
    await v.page.evaluate(() => window.__ctl.gotoPage(2))
    await until(v, 's.page.current === 2')
    expect((await v.page.locator('.de-pdf-page[data-page="2"]').boundingBox())!.width).toBeCloseTo(816, 0)
    const before = await run(v, 2, 'Revenue grew')
    await v.page.evaluate(() => window.__ctl.setZoom(2))
    await until(v, 's.zoom.effective === 2')
    await v.page.waitForTimeout(400)
    expect((await v.page.locator('.de-pdf-page[data-page="2"]').boundingBox())!.width).toBeCloseTo(1632, 0)
    // the page in view stays in view
    expect((await state(v)).page?.current).toBe(2)
    const after = await run(v, 2, 'Revenue grew')
    expect(after.width / before.width).toBeCloseTo(2, 1)
    expect(after.height / before.height).toBeCloseTo(2, 1)
    // still selected where it is drawn
    await drag(v, { x: after.x + 1, y: after.y + after.height / 2 }, { x: after.x + after.width * 0.3, y: after.y + after.height / 2 })
    expect(await selection(v)).toMatch(/^Revenue grew/)
  })

  test('its bookmarks are the outline: the one in view, followed', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', controller: 1 })
    await until(v, 's.outline && s.outline.items.length === 4 && s.outline.items[0].current')
    const s = await state(v)
    expect(s.outline!.items.map((i) => i.title)).toEqual(['office-engine', 'Quarterly numbers', 'Pages and zoom', 'A landscape page'])
    await v.page.evaluate((id) => window.__ctl.goto(id), s.outline!.items[2].id)
    await until(v, 's.page.current === 3 && s.outline.items[2].current')
  })

  test('a long file: only the pages near the view are drawn, its bytes read as they are needed', async () => {
    const v = await viewer({ src: 'samples/large-pages.pdf', controller: 1 })
    expect(await status(v)).toBe(`Page 1 of ${LONG}`)
    expect(await v.page.locator('.de-pdf-page').count()).toBeLessThan(8)
    await v.page.evaluate(() => window.__ctl.gotoPage(250))
    await until(v, 's.page.current === 250')
    await v.page.locator('.de-pdf-page[data-page="250"] .textLayer span', { hasText: `Page 250 of ${LONG}` }).waitFor()
    expect(await v.page.locator('.de-pdf-page').count()).toBeLessThan(8)
    expect(await v.page.locator('.de-pdf-page[data-page="1"]').count()).toBe(0)
    expect(await v.page.locator('.de-pdf-page canvas').count()).toBeLessThan(8)
  })

  test('File menu: the file itself, its text, its details, Print', async () => {
    const v = await viewer({ src: 'samples/sample.pdf' })
    const labels = await v.menuLabels()
    expect(labels).toEqual(expect.arrayContaining(['PDF document', 'Plain text', 'Document details', 'Print']))
    for (const l of ['Word document', 'Web page', 'Save']) expect(labels).not.toContain(l)
    const original = await v.downloadAs('PDF document')
    expect(original.name).toBe('sample.pdf')
    expect(original.bytes.equals(readFileSync(`${SAMPLES}/sample.pdf`))).toBe(true)
    const text = await v.downloadAs('Plain text')
    expect(text.name).toBe('sample.txt')
    expect(text.text).toContain('The quick brown fox jumps over the lazy dog.')
    expect(text.text).toContain('Pages of a file need not share a size')
    await v.menu('Document details')
    const details = await v.page.locator('.de-dialog').innerText()
    expect(details).toContain('PDF document')
    expect(details).toContain('office-engine sample')
    expect(details).toMatch(/Pages\s+4/)
    expect(details).toMatch(/Page size\s+8\.5 × 11 in/)
    await v.page.keyboard.press('Escape')
    // Print: the file itself, in a frame the browser prints
    await v.menu('Print')
    const frame = v.page.locator('iframe[src^="blob:"]')
    await frame.waitFor({ state: 'attached' })
    const printed = await v.page.evaluate(async () => {
      const f = document.querySelector<HTMLIFrameElement>('iframe[src^="blob:"]')!
      return [...new Uint8Array(await (await fetch(f.src)).arrayBuffer()).subarray(0, 5)]
    })
    expect(String.fromCharCode(...printed)).toBe('%PDF-')
  })

  test('pdf.js given as the address of its module file', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', pdfjs: 'url' })
    expect(await v.page.locator('.de-pdf-page[data-page="1"] .textLayer').innerText()).toContain('The quick brown fox')
    expect(v.errors).toEqual([])
  })

  test('without pdf.js: the view says so, the file can still be downloaded', async () => {
    const v = await viewer({ src: 'samples/sample.pdf', pdfjs: 0 }, { wait: false })
    await v.page.locator('.de-error', { hasText: 'it was not given pdf.js' }).waitFor()
    const original = await v.downloadAs('PDF document')
    expect(original.bytes.equals(readFileSync(`${SAMPLES}/sample.pdf`))).toBe(true)
  })

  test('a damaged file says so', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.chooseFile(() => v.menu('Open…'), { name: 'scan.pdf', mimeType: 'application/pdf', buffer: Buffer.from('%PDF-1.7\n%%EOF\n') })
    await v.page.locator('.de-error', { hasText: 'The file is damaged, or it is not a PDF file.' }).waitFor()
    expect(await v.title()).toBe('scan.pdf')
  })

  test('opened from the File menu', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.chooseFile(() => v.menu('Open…'), `${SAMPLES}/sample.pdf`)
    await v.page.locator('.de-pdf-page .textLayer span').first().waitFor()
    expect(await v.title()).toBe('sample.pdf')
  })
})

/** a page of two lines of text, turned by its /Rotate; `upright`: the text is turned back, as on a scanned page */
function turnedPdf(deg: number, upright = false): Uint8Array {
  // (a point of the page as shown, from its bottom left, on the page before the turn)
  const m = deg === 90 ? '0 1 -1 0 410 90' : deg === 180 ? '-1 0 0 -1 410 120' : deg === 270 ? '0 -1 1 0 90 510' : '1 0 0 1 90 480'
  const text = 'BT /F1 22 Tf ' + (upright ? `${m} Tm` : '90 480 Td') + ' 34 TL (Invoice for Northwind) Tj T* (Total due in January) Tj T* ET'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /Rotate ${deg} /MediaBox [0 0 500 600] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>`,
    `<< /Length ${text.length} >>\nstream\n${text}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ]
  let out = '%PDF-1.4\n'
  const at = objects.map((b, i) => {
    const o = out.length
    out += `${i + 1} 0 obj\n${b}\nendobj\n`
    return `${String(o).padStart(10, '0')} 00000 n \n`
  })
  const xref = out.length
  return new TextEncoder().encode(`${out}xref\n0 6\n0000000000 65535 f \n${at.join('')}trailer << /Size 6 /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`)
}

describe('a PDF page turned by its /Rotate (#391)', () => {
  for (const deg of [0, 90, 180, 270])
    test(`${deg}°: its text is selected where it is drawn, along its lines`, async () => {
      const v = await viewer({ src: 'gen/turned.pdf', name: 'turned.pdf' }, { viewport: { width: 760, height: 1000 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: Buffer.from(turnedPdf(deg)) })) })
      await v.page.locator('.textLayer span').first().waitFor()
      const page = (await v.page.locator('.de-pdf-page').first().boundingBox())!
      const k = page.width / (deg % 180 ? 600 : 500)
      // a point of the page before the turn, from its top left, on the screen
      const at = (x: number, y: number) => {
        const [px, py] = deg === 90 ? [600 - y, x] : deg === 180 ? [500 - x, 600 - y] : deg === 270 ? [y, 500 - x] : [x, y]
        return { x: page.x + px * k, y: page.y + py * k }
      }
      // (the baselines are 120 and 154 from the top)
      const box = await run(v, 1, 'Invoice')
      const mid = at(195, 114)
      expect(Math.abs(box.x + box.width / 2 - mid.x)).toBeLessThan(25)
      expect(Math.abs(box.y + box.height / 2 - mid.y)).toBeLessThan(25)
      await drag(v, at(91, 113), at(450, 113))
      expect(await selection(v)).toBe('Invoice for Northwind')
      await v.page.evaluate(() => getSelection()!.removeAllRanges())
      // to the gap below the lines: to the end of the last
      await drag(v, at(91, 113), at(150, 300))
      expect((await selection(v)).split('\n')).toEqual(['Invoice for Northwind', 'Total due in January'])
      expect(v.errors).toEqual([])
    })

  for (const deg of [90, 180, 270])
    test(`${deg}°, its text turned back to be read upright (a scan, a wide table): selected as on a page not turned`, async () => {
      const v = await viewer({ src: 'gen/turned.pdf', name: 'turned.pdf' }, { viewport: { width: 760, height: 1000 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: Buffer.from(turnedPdf(deg, true)) })) })
      await v.page.locator('.textLayer span').first().waitFor()
      const [one, two] = [await run(v, 1, 'Invoice'), await run(v, 1, 'Total')]
      // (upright on the screen, one below the other)
      expect(one.width).toBeGreaterThan(one.height * 4)
      expect(two.y).toBeGreaterThan(one.y + one.height / 2)
      const start = { x: one.x + 1, y: one.y + one.height / 2 }
      // to the right of the line it began on, then below the last
      await drag(v, start, { x: one.x + one.width + 40, y: start.y })
      expect(await selection(v)).toBe('Invoice for Northwind')
      await v.page.evaluate(() => getSelection()!.removeAllRanges())
      await drag(v, start, { x: two.x + 40, y: two.y + two.height + 60 })
      expect((await selection(v)).split('\n')).toEqual(['Invoice for Northwind', 'Total due in January'])
      expect(v.errors).toEqual([])
    })
})
