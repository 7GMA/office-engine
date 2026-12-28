/** End and Home in a PDF file whose pages have different sizes (#890) */
import { expect, test } from 'bun:test'
import { sizedPdf } from '../test/pdf-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const A5: [number, number] = [420, 595]
const A4: [number, number] = [595, 842]
const A3: [number, number] = [842, 1191]
const open = async (first: [number, number], rest: [number, number], count = 60) => {
  const v = await viewer({ src: 'gen/s.pdf', name: 's.pdf', controller: 1 }, { viewport: { width: 1200, height: 800 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: Buffer.from(sizedPdf([first, ...Array(count - 1).fill(rest)])) })) })
  await v.page.locator('.de-pdf-page[data-page="1"] canvas').waitFor()
  await v.page.locator('.de-pdf-page[data-page="1"]').click()
  return v
}
type V = Awaited<ReturnType<typeof open>>
/** the page in view and how far the view is from the start and the end of the file, once nothing moves */
const place = async (v: V) => {
  let was = ''
  for (let i = 0; i < 40; i++) {
    const now = await v.page.evaluate(() => {
      const el = document.querySelector('.de-pdf')!
      return JSON.stringify({ page: window.__ctl.snapshot().page?.current, top: el.scrollTop, left: el.scrollHeight - el.clientHeight - el.scrollTop })
    })
    if (now === was && i > 4) break
    was = now
    await v.page.waitForTimeout(150)
  }
  return JSON.parse(was) as { page: number; top: number; left: number }
}

for (const [what, first, rest] of [['A5, then A4', A5, A4], ['A4, then A3', A4, A3], ['A3, then A5', A3, A5], ['all A4', A4, A4]] as const)
  test(`${what}: End goes to the end, Home to the start`, async () => {
    const v = await open(first, rest)
    await v.page.keyboard.press('End')
    let at = await place(v)
    expect(at.page).toBe(60)
    expect(at.left).toBeLessThan(2)
    await v.page.keyboard.press('Home')
    at = await place(v)
    expect([at.page, at.top]).toEqual([1, 0])
    expect(v.errors).toEqual([])
  })

test('scrolled away from the end the view stays with the reader, also when the size changes', async () => {
  const v = await open(A5, A4)
  await v.page.keyboard.press('Control+End')
  await place(v)
  await v.page.mouse.move(600, 400)
  await v.page.mouse.wheel(0, -3000)
  const at = await place(v)
  expect(at.page).toBeGreaterThan(54)
  expect(at.page).toBeLessThan(60)
  await v.page.setViewportSize({ width: 700, height: 800 })
  const now = await place(v)
  expect(Math.abs(now.page - at.page)).toBeLessThan(2)
})

test('at the end the view stays there when the window gets narrower', async () => {
  const v = await open(A5, A4, 20)
  await v.page.keyboard.press('End')
  await place(v)
  await v.page.setViewportSize({ width: 600, height: 800 })
  expect((await place(v)).left).toBeLessThan(2)
})
