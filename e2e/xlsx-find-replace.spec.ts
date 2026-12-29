/** Find with wildcards and Replace in dates, from the bar (#356) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="200" formatCode="yyyy-mm-dd"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="200" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('a date stays a date, a star finds more than itself', async () => {
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="16" customWidth="1"/></cols>', rows: rows([[{ v: 46000, s: 1 }], ['a*b'], ['axxb'], ['c']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'find.xlsx', editable: true, onSave: true })
  await v.clickCell('C1')
  await v.page.keyboard.press('ControlOrMeta+h')
  const find = v.page.locator('.de-find input[aria-label="Find"]')
  const count = (text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text, { timeout: 10_000 })
  await find.fill('a*b')
  await count('1 / 2')
  await find.fill('a~*b')
  await count('1 / 1')
  const all = async (q: string, by: string) => {
    await find.fill(q)
    await count('1 / 1')
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill(by)
    await v.page.locator('.de-find button', { hasText: 'All' }).click()
  }
  await all('2025', '2030')
  await v.waitShown('A1', '2030-12-09')
  await all('-12-', '-')
  // (the message of the one before may still be there)
  await v.page.locator('.de-toast', { hasText: 'a date or time that would be none' }).waitFor()
  expect(await v.shown('A1')).toBe('2030-12-09')
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A1', '2025-12-09')
  expect(v.errors).toEqual([])
})
