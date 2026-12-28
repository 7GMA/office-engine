/** Links and bookmarks of a PDF file that lead to a place on a page turned by its /Rotate (#837) */
import { expect, test } from 'bun:test'
import { destPdf } from '../test/pdf-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = (o: Parameters<typeof destPdf>[0]) =>
  viewer({ src: 'gen/dest.pdf', name: 'dest.pdf', controller: 1 }, { viewport: { width: 1200, height: 800 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: Buffer.from(destPdf(o)) })) })
type V = Awaited<ReturnType<typeof open>>
/** goes there by the bookmark; how far below the top of the view the page and its word are, once nothing moves */
const go = async (v: V, on: number) => {
  await v.page.waitForFunction(() => window.__ctl.snapshot().outline?.items.length === 1)
  await v.page.evaluate(() => window.__ctl.goto(window.__ctl.snapshot().outline!.items[0].id))
  return places(v, on)
}
const places = async (v: V, on: number) => {
  await v.page.locator(`.de-pdf-page[data-page="${on}"] .textLayer span`).first().waitFor()
  await v.page.waitForTimeout(500)
  return v.page.evaluate((n) => {
    const page = document.querySelector(`.de-pdf-page[data-page="${n}"]`)!
    let view = page.parentElement!
    while (view.scrollHeight <= view.clientHeight + 1 || getComputedStyle(view).overflowY === 'visible') view = view.parentElement!
    const y = view.getBoundingClientRect().top
    return { page: page.getBoundingClientRect().top - y, word: page.querySelector('.textLayer span')!.getBoundingClientRect().top - y }
  }, on)
}
// (the word's top is about 20 px above the point it stands at)
const seen = (word: number) => {
  expect(word).toBeGreaterThan(-25)
  expect(word).toBeLessThan(40)
}

for (const [rotate, at] of [[0, [100, 400]], [90, [300, 200]], [180, [500, 400]], [270, [300, 600]]] as const)
  test(`/Rotate ${rotate}: a bookmark and a link show the place at the top of the view`, async () => {
    const o = { rotate, at: [...at] as [number, number], dest: `/XYZ ${at[0]} ${at[1]} null` }
    const v = await open(o)
    seen((await go(v, 2)).word)
    await v.page.evaluate(() => window.__ctl.gotoPage(1))
    await v.page.waitForTimeout(300)
    await v.page.locator('.de-pdf-page[data-page="1"] .de-pdf-links a').click()
    seen((await places(v, 2)).word)
    expect(v.errors).toEqual([])
  })

test('a turned page far down, its size not read before: the place is right all the same', async () => {
  const v = await open({ rotate: 270, at: [200, 600], dest: '/XYZ 200 600 null', on: 30, pages: 40 })
  seen((await go(v, 30)).word)
  expect(v.errors).toEqual([])
})

test('nothing says how far down it is: the top of the page', async () => {
  for (const [rotate, dest] of [[90, '/XYZ null 700 null'], [270, '/FitH 700'], [270, '/Fit'], [0, '/FitV 300'], [0, '/XYZ 300 null null']] as const) {
    const v = await open({ rotate, dest })
    expect(Math.abs((await go(v, 2)).page - 16)).toBeLessThan(20)
  }
  // a place across is one down on a page turned on its side
  const v = await open({ rotate: 90, at: [300, 200], dest: '/FitV 300' })
  seen((await go(v, 2)).word)
})
