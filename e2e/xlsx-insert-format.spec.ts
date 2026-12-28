/** A row and a column inserted from the menu are formatted as their neighbour (#359) */
import { expect, test } from 'bun:test'
import { book, cell } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="2"><xf/><xf numFmtId="4" fillId="2" applyNumberFormat="1" applyFill="1"/></cellXfs></styleSheet>'

test('a row below and a column to the right, by the menu (#359)', async () => {
  const blob = await book({
    styles: STYLES,
    sheets: [{ name: 'Prices', head: '<cols><col min="2" max="2" width="20" customWidth="1"/></cols>', rows: `<row r="1">${cell('A1', 'Item')}${cell('B1', 'Price')}</row><row r="2" ht="40" customHeight="1">${cell('A2', 'Lamp')}${cell('B2', { s: 1, v: 1234.5 })}</row><row r="3">${cell('A3', 'Desk')}${cell('B3', { s: 1, v: 1300 })}</row>` }],
  })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'prices.xlsx', editable: true })
  const menu = async (ref: string, item: RegExp) => {
    const p = await v.cellPoint(ref)
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').getByText(item).click()
  }
  const head = async (sel: string, text: string) => (await v.page.locator(sel).filter({ hasText: new RegExp(`^${text}$`) }).first().boundingBox())!
  const color = (ref: string) => v.cellPoint(ref).then((p) => v.page.evaluate(({ x, y }) => document.elementsFromPoint(x, y).map((e) => getComputedStyle(e).backgroundColor).find((c) => c === 'rgb(255, 242, 204)'), p))
  await menu('B2', /^Insert 1 row below/)
  await v.waitShown('A4', 'Desk')
  await v.typeCell('B3', '99')
  await v.waitShown('B3', '99.00')
  expect(await color('B3')).toBe('rgb(255, 242, 204)')
  expect((await head('.de-head-r', '3')).height).toBe((await head('.de-head-r', '2')).height)
  await menu('B3', /^Insert 1 column right/)
  await v.typeCell('C2', '7')
  await v.waitShown('C2', '7.00')
  expect((await head('.de-head-c', 'C')).width).toBe((await head('.de-head-c', 'B')).width)
  // each insert is one Undo
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('C2', '')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('B3', '1,300.00')
  expect(v.errors).toEqual([])
})
