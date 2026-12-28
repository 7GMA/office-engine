/** The page the status line and the controller say is in view, at the end of the document too (#291) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** scrolls to `y` (Infinity: the end) and says which page the view has then */
const at = async (v: Viewer, y: number) => {
  await v.page.evaluate((to) => {
    const sc = document.querySelector<HTMLElement>('.de-scroll')!
    sc.scrollTop = Math.min(to, sc.scrollHeight)
  }, Number.isFinite(y) ? y : 1e9)
  await v.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r, 30)))))
  return page(v)
}
const page = (v: Viewer) => v.page.evaluate(() => window.__ctl.snapshot().page!.current)
/** the pages said on the way down, each once */
const wayDown = async (v: Viewer) => {
  const end = await v.page.evaluate(() => {
    const sc = document.querySelector<HTMLElement>('.de-scroll')!
    return sc.scrollHeight - sc.clientHeight
  })
  const seen: number[] = []
  for (let y = 0; y < end + 30; y += 30) {
    const n = await at(v, y)
    if (seen.at(-1) !== n) seen.push(n)
  }
  return seen
}
const serve = async (body: string, sectPr?: string) => {
  const b64 = Buffer.from(await (await bareDocx(body, sectPr ? { sectPr } : {})).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', controller: true })
}
const zoom = async (v: Viewer, z: number) => {
  await v.page.evaluate((x) => window.__ctl.setZoom(x), z)
  await v.page.waitForFunction((x) => window.__ctl.snapshot().zoom!.value === x && window.__ctl.snapshot().page!.count > 0, z)
  await v.page.waitForTimeout(200)
}

test('zoomed out, the end of the document is its last page, the start its first, and each page has its turn (#291)', async () => {
  const v = await viewer({ src: 'samples/sample.docx', controller: true })
  await zoom(v, 0.5)
  expect(await at(v, Infinity)).toBe(7)
  expect(await v.status()).toContain('Page 7 of 7')
  expect(await wayDown(v)).toEqual([1, 2, 3, 4, 5, 6, 7])
  await zoom(v, 1)
  expect(await at(v, Infinity)).toBe(7)
  expect(await at(v, 0)).toBe(1)
  expect(v.errors).toEqual([])
})

test('a page gone to is the current one, though the end of the document keeps it from the top (#291)', async () => {
  const v = await viewer({ src: 'samples/sample.docx', controller: true })
  await zoom(v, 0.5)
  // a host's buttons for the page before and after
  const step = async (d: number) => {
    await v.page.evaluate((x) => window.__ctl.gotoPage(window.__ctl.snapshot().page!.current + x), d)
    await v.page.waitForTimeout(120)
    return page(v)
  }
  expect(await at(v, Infinity)).toBe(7)
  expect([await step(-1), await step(-1), await step(-1)]).toEqual([6, 5, 4])
  expect([await step(1), await step(1), await step(1), await step(1)]).toEqual([5, 6, 7, 7])
  expect(v.errors).toEqual([])
})

test('a document hardly longer than the view, and short pages between long ones (#291)', async () => {
  const br = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
  const two = await serve(para('one') + br + para('two'))
  // (two pages of 528 px in a view of about 950)
  await zoom(two, 0.5)
  expect(await wayDown(two)).toEqual([1, 2])
  const sz = (h: number) => `<w:pgSz w:w="12240" w:h="${h}"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/>`
  const sect = (h: number) => `<w:p><w:pPr><w:sectPr>${sz(h)}</w:sectPr></w:pPr></w:p>`
  const mixed = await serve(para('A') + sect(15840) + para('B') + sect(4000) + para('C') + sect(15840) + para('D') + sect(4000) + para('E'), sz(4000))
  await zoom(mixed, 0.5)
  expect(await wayDown(mixed)).toEqual([1, 2, 3, 4, 5])
  expect([...two.errors, ...mixed.errors]).toEqual([])
})
