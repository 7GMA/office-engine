/** A note is read where it is: beside its cell when the pointer rests there, and all the time when it is set so (#354) */
import { expect, test } from 'bun:test'
import { notesBook } from '../test/notes-builder'
import { useBrowser, viewer, type Params } from './harness'

useBrowser()

const NOTES = [
  { ref: 'B2', text: 'Ann:\nper box of 12', author: 'Ann' },
  { ref: 'B4', text: 'Fill in the yellow cells', author: 'Bo', visible: '<x:Visible/>', anchor: '4, 10, 5, 0, 6, 40, 8, 10', fill: '#ccffcc' },
]
const open = async (params: Params = {}) => {
  const b64 = Buffer.from(await (await notesBook(NOTES)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'notes.xlsx', ...params })
}

test('the pointer on a cell shows its note beside it; away from it, it is gone', async () => {
  const v = await open()
  const card = v.page.locator('.de-note-card')
  const at = await v.cellPoint('B2')
  await v.page.mouse.move(at.x, at.y)
  await card.waitFor({ timeout: 8000 })
  expect(await card.innerText()).toBe('Ann\nper box of 12')
  const box = (await card.boundingBox())!
  expect(box.x).toBeGreaterThan(at.x)
  const off = await v.cellPoint('C6')
  await v.page.mouse.move(off.x, off.y)
  await card.waitFor({ state: 'detached', timeout: 8000 })
  // a click shows the thread in the panel, and no card over the sheet
  await v.page.mouse.click(at.x, at.y)
  await v.page.waitForTimeout(500)
  expect(await card.count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('the keyboard shows it too, and Escape puts it away', async () => {
  const v = await open({ editable: true, onSave: true })
  const card = v.page.locator('.de-note-card')
  await v.clickCell('B1')
  await v.page.keyboard.press('ArrowDown')
  await card.waitFor({ timeout: 8000 })
  await v.page.keyboard.press('Escape')
  await card.waitFor({ state: 'detached', timeout: 8000 })
  await v.page.keyboard.press('ArrowUp')
  await v.page.keyboard.press('ArrowDown')
  await card.waitFor({ timeout: 8000 })
  // typing in the cell: no card over it
  await v.page.keyboard.press('5')
  await card.waitFor({ state: 'detached', timeout: 8000 })
  expect(v.errors).toEqual([])
})

test('a note that stays visible is drawn at its place, and goes with its cell', async () => {
  const v = await open({ editable: true, onSave: true })
  const note = v.page.locator('.de-note')
  await note.waitFor({ timeout: 8000 })
  expect(await note.innerText()).toBe('Fill in the yellow cells')
  expect(await note.evaluate((e) => getComputedStyle(e).backgroundColor)).toBe('rgb(204, 255, 204)')
  const top = async () => (await note.boundingBox())!.y
  const was = await top()
  const row6 = await v.cellPoint('E6')
  expect(Math.abs(was - row6.y)).toBeLessThan(14)
  // a click on it is a click on the cell under it
  await v.page.mouse.click(row6.x + 20, row6.y + 5)
  expect(await v.page.locator('.de-fx-ref').innerText()).toBe('E6')
  await v.page.mouse.move(...(await v.cellPoint('B4').then((p) => [p.x, p.y] as [number, number])))
  await v.page.waitForTimeout(600)
  expect(await v.page.locator('.de-note-card').count()).toBe(0)
  expect(v.errors).toEqual([])
})
