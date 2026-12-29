import { describe, expect, test } from 'bun:test'
import { sizedPdf } from '../test/pdf-builder'
import { rowsToXlsx } from '../src/core/convert'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORTRAIT = [595, 842] as const
const LANDSCAPE = [842, 595] as const

/** opens a file made here */
const opened = (body: Uint8Array, name: string, width: number, height = 700) =>
  viewer({ src: `gen/${name}`, name, controller: 1 }, { viewport: { width, height }, touch: true, setup: (v) => v.ctx.route('**/gen/*', (r) => r.fulfill({ body: Buffer.from(body) })) })

/** the left and right sides of page `n`, scrolled to */
async function sides(v: Viewer, n: number) {
  await v.page.evaluate((n) => window.__ctl.gotoPage(n), n)
  const page = v.page.locator(`.de-pdf-page[data-page="${n}"]`)
  await page.locator('canvas').waitFor()
  await v.page.waitForTimeout(300)
  const b = (await page.boundingBox())!
  return { left: b.x, right: b.x + b.width, ratio: b.width / b.height }
}

describe('a narrow viewer (#449)', () => {
  test('sheet: every tab is reached while cells are selected, and the figures are beside or under the tabs', async () => {
    for (const width of [320, 390, 1000]) {
      const v = await viewer({ src: 'samples/sample.xlsx' }, { viewport: { width, height: 700 }, touch: true })
      await v.page.locator('.de-cell', { hasText: 'North' }).first().tap()
      const stats = v.page.locator('.de-tab-stats')
      await v.page.waitForFunction(() => /Count: 1(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
      const bar = (await stats.boundingBox())!
      expect(bar.x + bar.width).toBeLessThanOrEqual(width)
      const tab = (await v.page.getByRole('tab', { name: 'Notes' }).boundingBox())!
      expect(tab.x + tab.width).toBeLessThan(width)
      // (no higher than before beside them)
      if (width >= 640) expect((await v.page.locator('.de-tab-bar').boundingBox())!.height).toBe(34)
      // (under the tabs where there is no room beside them)
      expect(bar.y >= tab.y + tab.height - 1).toBe(width < 640)
      await v.page.touchscreen.tap(tab.x + tab.width / 2, tab.y + tab.height / 2)
      await v.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'Notes')
      expect(v.errors).toEqual([])
    }
  })

  test('sheet: figures as long as they get leave the tabs their part in a wide viewer', async () => {
    const big = await rowsToXlsx([['123456789012.25', '987654321098.75', '555555555555.5']], 'Sums')
    const v = await opened(new Uint8Array(await big.arrayBuffer()), 'big.xlsx', 700)
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    const tabs = (await v.page.locator('.de-tabs').boundingBox())!
    expect(tabs.width).toBeGreaterThan(270)
  })

  test('document: the Find field is not under the outline button', async () => {
    const v = await viewer({ src: 'samples/sample.docx' }, { viewport: { width: 320, height: 600 }, touch: true })
    await v.page.locator('.de-outline-toggle').waitFor()
    await v.page.keyboard.press('ControlOrMeta+f')
    const field = v.page.locator('.de-find input').first()
    await field.waitFor()
    const hit = await field.evaluate((el) => { const b = el.getBoundingClientRect(); return [4, b.width / 2, b.width - 4].map((x) => document.elementFromPoint(b.left + x, b.top + b.height / 2) === el) })
    expect(hit).toEqual([true, true, true])
    // closed, the button is there again
    await v.page.keyboard.press('Escape')
    await field.waitFor({ state: 'detached' })
    await v.page.locator('.de-outline-toggle').tap()
    await v.page.locator('.de-outline').waitFor()
  })

  test('PDF at Fit: a wider page later in the file is in view as a whole, and does not push the others out', async () => {
    const v = await opened(sizedPdf([PORTRAIT, PORTRAIT, PORTRAIT, LANDSCAPE, PORTRAIT]), 'mixed.pdf', 390)
    const first = await sides(v, 1)
    const wide = await sides(v, 4)
    expect(wide.left).toBeGreaterThanOrEqual(0)
    expect(wide.right).toBeLessThanOrEqual(390)
    expect(wide.ratio).toBeCloseTo(842 / 595, 1)
    // its size is known now: the pages around it are where they were
    for (const n of [1, 3, 5]) {
      const at = await sides(v, n)
      expect(at.left).toBeCloseTo(first.left, 0)
      expect(at.right).toBeCloseTo(first.right, 0)
    }
    expect(await v.page.locator('[data-testid=de-pdf]').evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('PDF at a zoom of its own: every page starts in view, the wide one is scrolled to its end', async () => {
    const v = await opened(sizedPdf([PORTRAIT, LANDSCAPE, PORTRAIT]), 'mixed.pdf', 390)
    await v.page.evaluate(() => window.__ctl.setZoom(1))
    await v.page.waitForFunction(() => window.__ctl.snapshot().zoom?.effective === 1)
    const wide = await sides(v, 2)
    const last = await sides(v, 3)
    expect(wide.right - wide.left).toBeCloseTo((842 * 96) / 72, 0)
    for (const p of [wide, last]) {
      expect(p.left).toBeGreaterThanOrEqual(0)
      expect(p.left).toBeLessThan(40)
    }
    expect(await v.page.locator('[data-testid=de-pdf]').evaluate((el) => el.scrollWidth)).toBeGreaterThanOrEqual(Math.round(wide.right))
    expect(v.errors).toEqual([])
  })
})
