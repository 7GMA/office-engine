/** A protected sheet is filled in with Tab, a locked cell refuses the first key, a hidden formula is not shown (#419) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Params, type Viewer } from './harness'

useBrowser()

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf applyProtection="1"><protection locked="0"/></xf><xf applyProtection="1"><protection hidden="1"/></xf><xf applyProtection="1"><protection locked="0" hidden="1"/></xf></cellXfs></styleSheet>'
const FORM = rows([
  ['Item', 'Price', 'Total', 'Note'],
  ['Pen', { s: 1, v: 3 }, { f: 'B2*1234', v: 3702, s: 2 }, { s: 1 }],
  ['Ink', { s: 1, v: 5 }, { f: 'B3*2', v: 10, s: 3 }, 'locked'],
])
const open = async (tail = '<sheetProtection sheet="1"/>', params: Params = {}) => {
  const b64 = Buffer.from(await (await book({ styles: STYLES, sheets: [{ name: 'Form', rows: FORM, tail }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'form.xlsx', editable: true, onSave: true, ...params })
}
const active = async (v: Viewer, cell: string) => {
  await v.page.waitForFunction((r) => document.querySelector<HTMLElement>('.de-fx')?.dataset.shown === r, cell, { timeout: 10_000 }).catch(() => {})
  expect(await v.page.locator('.de-fx').getAttribute('data-shown')).toBe(cell)
}
const bar = (v: Viewer) => v.page.locator('textarea.de-fx-val').inputValue()
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const cells = async (v: Viewer, ...list: string[]) => {
  const s = await xlsxSheet((await v.save()).bytes)
  return list.map((c) => s.cell(c)).join('|')
}

test('Tab goes to the next unlocked cell, with what is typed, and round', async () => {
  const v = await open()
  await v.clickCell('B2')
  await keys(v, '7', 'Tab')
  await active(v, 'D2')
  await keys(v, 'x', 'Tab')
  await active(v, 'B3')
  await keys(v, '8', 'Tab')
  await active(v, 'C3')
  await keys(v, 'Tab')
  await active(v, 'B2')
  await keys(v, 'Shift+Tab')
  await active(v, 'C3')
  // the arrows still go to every cell, and Tab on from a locked one
  await keys(v, 'ArrowUp')
  await active(v, 'C2')
  await keys(v, 'Tab')
  await active(v, 'D2')
  expect(await cells(v, 'B2', 'D2', 'B3')).toBe('7|x|8')
  // Enter after Tabs goes to the row below, to the column they began in
  await v.clickCell('B2')
  await keys(v, 'Tab', 'Enter')
  await active(v, 'B3')
  expect(v.errors).toEqual([])
})

test('a locked cell refuses the first key, F2, Backspace and a double click', async () => {
  const v = await open()
  const editor = v.page.locator('.de-cell-ruler')
  await v.clickCell('A2')
  await keys(v, '9')
  expect(await v.toast()).toContain('locked')
  await keys(v, '9', 'F2', 'Backspace')
  await v.page.waitForTimeout(150)
  // nothing is being typed: the arrow moves, and nothing was entered
  await keys(v, 'ArrowRight')
  await active(v, 'B2')
  await v.clickCell('A3')
  const at = await v.cellPoint('A3')
  await v.page.mouse.dblclick(at.x, at.y)
  await v.page.waitForTimeout(150)
  await keys(v, 'z')
  await v.clickCell('B2')
  await keys(v, '1', 'Enter')
  expect(await editor.count()).toBe(0)
  expect(await cells(v, 'A2', 'A3', 'B2')).toBe('Pen|Ink|1')
  expect(v.errors).toEqual([])
})

test('a hidden formula is not in the formula bar, nor in the editor of its cell', async () => {
  const v = await open()
  await v.clickCell('C2')
  await active(v, 'C2')
  expect(await bar(v)).toBe('')
  // (unlocked: it can be typed over, and is kept when nothing is typed)
  await v.clickCell('C3')
  await active(v, 'C3')
  expect(await bar(v)).toBe('')
  await keys(v, 'F2', 'Enter')
  await v.clickCell('B3')
  await keys(v, '6', 'Enter')
  await v.waitShown('C3', '12')
  await v.clickCell('C3')
  await keys(v, 'Backspace', 'Enter')
  await v.waitShown('C3', '')
  expect(v.errors).toEqual([])
  const plain = await open('')
  await plain.clickCell('C2')
  await active(plain, 'C2')
  expect(await bar(plain)).toBe('=B2*1234')
})

test('a selected block: Tab and Enter stop at its unlocked cells', async () => {
  const v = await open()
  await v.selectRange('A1', 'D3')
  await keys(v, 'Tab')
  await active(v, 'B2')
  await keys(v, 'Tab')
  await active(v, 'D2')
  await keys(v, 'Enter')
  await active(v, 'B2')
  await keys(v, 'Enter')
  await active(v, 'B3')
  expect(await v.page.locator('.de-fx-ref').innerText()).toBe('A1:D3')
  expect(v.errors).toEqual([])
})
