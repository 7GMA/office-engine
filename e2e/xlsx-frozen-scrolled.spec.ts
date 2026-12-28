/** Rows frozen from another row than the first (`<sheetView topLeftCell>`): seen from that row on, back when unfrozen (#626) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const items = Array.from({ length: 80 }, (_, i) => [`Item ${i + 1}`, i + 1])
const open = async (view: string) => {
  const body = Buffer.from(await (await book({ sheets: [{ name: 'S', head: `<sheetViews>${view}</sheetViews>`, rows: rows(items) }] })).arrayBuffer())
  const v = await viewer({ src: 'gen/frozen.xlsx', name: 'frozen.xlsx', editable: true }, { viewport: { width: 1400, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-ebar').first().waitFor()
  return v
}
type V = Awaited<ReturnType<typeof open>>
/** the numbers of the row headers, from the top of the view */
const heads = (v: V) =>
  v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('[data-row]')].map((e) => [e.getBoundingClientRect().top, Number(e.textContent)] as const).sort((a, b) => a[0] - b[0]).map((x) => x[1]).slice(0, 4))

test('row 20 is frozen, the sheet goes on under it; the rows above are back once nothing is frozen', async () => {
  const v = await open('<sheetView workbookViewId="0" topLeftCell="A20"><pane ySplit="1" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView>')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  expect(await heads(v)).toEqual([20, 21, 22, 23])
  // scrolled: row 20 stays
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 400))
  await v.page.waitForFunction(() => document.querySelector('[data-row="45"]'))
  const at = await heads(v)
  expect(at[0]).toBe(20)
  expect(at[1]).toBeGreaterThan(35)
  // Ctrl+Home and the arrows do not leave what can be seen; a click is on the cell under it
  await v.clickCell('B42')
  await v.page.waitForFunction(() => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === '42')
  await v.page.keyboard.press('Control+Home')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  await v.page.keyboard.press('ArrowUp')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  await v.clickCell('B20')
  await v.page.waitForFunction(() => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === '20')
  await v.pick('View: freeze, gridlines', 'Unfreeze')
  await v.page.waitForFunction(() => document.querySelector('[data-row="1"]'))
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 0))
  await v.page.waitForFunction(() => document.querySelector('[data-row="0"]'))
  expect(await heads(v)).toEqual([1, 2, 3, 4])
  expect(v.errors).toEqual([])
})
