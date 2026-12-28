import { describe, expect, test } from 'bun:test'
import { calibri, NUMBERS, numberBook, TILTED_WHOLE } from '../test/number-fit-book'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** the sheet of numbers, in a font as wide as Calibri times `wider` */
async function open(wider = 1) {
  const b64 = Buffer.from(await (await numberBook()).arrayBuffer()).toString('base64')
  const v = await viewer({ src: '' })
  await v.page.evaluate(
    ([file, font]) => {
      const bytes = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0))
      window.__setProps({ src: new Blob([bytes(file)]), name: 'numbers.xlsx', editable: true, fonts: [{ family: 'Calibri', src: bytes(font).buffer }] })
    },
    [b64, Buffer.from(calibri(wider)).toString('base64')] as const,
  )
  await v.ready('xlsx')
  await v.page.waitForFunction(() => [...document.fonts].some((f) => f.family === 'Calibri' && f.status === 'loaded'))
  await v.waitShown('D3', 'North')
  return v
}

/** the box of a cell and of its text as drawn */
const boxes = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const span = [...document.querySelectorAll('.de-grid .de-cell > span')].find((e) => e.textContent === text)!
    const [a, b] = [span.parentElement!.getBoundingClientRect(), span.getBoundingClientRect()]
    return { cell: { left: a.left, right: a.right, top: a.top, bottom: a.bottom }, text: { left: b.left, right: b.right, top: b.top, bottom: b.bottom } }
  }, text)

/** waits for a cell to show a number. How many # fill a cell is not compared: systems round the width of a letter differently. */
async function waitNumber(v: Viewer, { at, shown }: { at: string; shown: string }) {
  if (shown[0] !== '#') return v.waitShown(at, shown)
  for (let i = 0; i < 50 && !/^#+$/.test(await v.shown(at)); i++) await v.page.waitForTimeout(100)
  expect([at, (await v.shown(at)).replace(/#+/, '#')]).toEqual([at, '#'])
}

describe('numbers in narrow columns', () => {
  test('what fits is shown whole, a format that cannot change is never rounded, turned and shrunk ones show their value (#649, #732, #653)', async () => {
    const v = await open()
    for (const n of NUMBERS) await waitNumber(v, n)
    for (const text of ['4,572,000', '01/12/2026', '1,234,567']) {
      const { cell, text: t } = await boxes(v, text)
      expect([text, t.left >= cell.left - 0.5, t.right <= cell.right + 0.5, t.top >= cell.top - 0.5, t.bottom <= cell.bottom + 0.5]).toEqual([text, true, true, true, true])
    }
    // (tilted, the text that is not whole in its cell is not cut by it)
    const cut = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-grid .de-cell')].filter((e) => e.textContent === '01/12/2026').map((e) => getComputedStyle(e).overflowX))
    expect(cut).toEqual(['hidden', 'visible'])
    // the others are whole inside their cell, the letters themselves, whichever way they are tilted and aligned
    for (const text of TILTED_WHOLE) {
      const out = await v.page.evaluate((text) => {
        const span = [...document.querySelectorAll('.de-grid .de-cell > span')].find((e) => e.textContent === text)!
        const range = document.createRange()
        range.selectNodeContents(span)
        const [a, b] = [span.parentElement!.getBoundingClientRect(), range.getBoundingClientRect()]
        return [a.left - b.left, a.top - b.top, b.right - a.right, b.bottom - a.bottom].map((x) => Math.max(0, Math.round(x)))
      }, text)
      expect([text, out]).toEqual([text, [0, 0, 0, 0]])
    }
    // typed into a column of the default width: as in the file
    await v.typeCell('E5', '12345678')
    await v.waitShown('E5', '12345678')
    expect(v.errors).toEqual([])
  })

  test('one decimal more for a number that shrinks to its cell starts from the number, not from what would have fitted', async () => {
    const v = await open()
    await v.clickCell('C10')
    await v.btn('Increase decimal places').click()
    await v.waitShown('C10', '1234567.8910')
    expect(v.errors).toEqual([])
  })

  test('in a wider font the number is drawn narrower and stays in its cell', async () => {
    const v = await open(1.25)
    for (const n of NUMBERS.filter((x) => x.at[0] === 'A')) await v.waitShown(n.at, n.shown)
    const { cell, text } = await boxes(v, '4,572,000')
    expect(text.left).toBeGreaterThanOrEqual(cell.left - 0.5)
    expect(text.right).toBeLessThanOrEqual(cell.right + 0.5)
    expect(v.errors).toEqual([])
  })

  test('a double click on the edge of a column leaves out a title merged across columns (#717)', async () => {
    const v = await open()
    const width = () => v.page.evaluate(() => [...document.querySelectorAll('.de-head-c')].find((e) => e.textContent === 'D')!.getBoundingClientRect().width)
    expect(await width()).toBe(64)
    const b = (await v.page.locator('.de-grip-c[data-grip-col="3"]').boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-head-c')].find((e) => e.textContent === 'D')!.getBoundingClientRect().width !== 64)
    expect(await width()).toBeLessThan(64)
    expect(await v.shown('D2')).toBe('Region')
    expect(v.errors).toEqual([])
  })
})
