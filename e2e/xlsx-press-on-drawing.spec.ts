/** A click on a chart, a picture or a shape: the keys after it do not empty or write over the cells hidden there (#1252) */
import { expect, test } from 'bun:test'
import { overBook } from '../test/xlsx-over-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (file: Blob, params = {}) => {
  const v = await viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'x.xlsx', editable: true, onSave: true, ...params },
    { viewport: { width: 1300, height: 700 } },
  )
  return v
}
const drawn = async (v: Viewer) => {
  await v.page.locator('.de-xl-chart').waitFor()
  await v.page.waitForFunction(() => [...document.querySelectorAll<HTMLImageElement>('.de-grid img')].length >= 3 && [...document.querySelectorAll<HTMLImageElement>('.de-grid img')].every((i) => i.complete))
}
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const at = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
/** a number typed in a cell that nothing covers, once the total has it: all that was sent before is done */
const settled = async (v: Viewer, ref: string, total: string) => {
  await v.typeCell(ref, '1')
  await v.waitShown('A1', total)
}

test('a chart, a picture, an oval, a text box: Delete, typing, F2, Backspace, cut, paste and the keys that fill do nothing, and it is said', async () => {
  const v = await open(await overBook())
  await drawn(v)
  await v.clickCell('B5')
  for (const ref of ['D5', 'H3', 'K3', 'D13', 'L12']) {
    await v.clickCell(ref)
    // (the cell that was selected stays it: it can be seen)
    expect([ref, await at(v)]).toEqual([ref, 'B5'])
    await keys(v, 'Delete')
    expect(await v.toast()).toContain('lies over the cells')
    await v.page.keyboard.type('7')
    await keys(v, 'F2', 'Backspace', 'ControlOrMeta+d', 'ControlOrMeta+r', 'Control+Semicolon', 'Alt+Equal', 'ControlOrMeta+x')
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
    const p = await v.cellPoint(ref)
    await v.page.mouse.dblclick(p.x, p.y)
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
  }
  // drawn over the chart: no block of cells
  const [a, b] = [await v.cellPoint('C3'), await v.cellPoint('E7')]
  await v.page.mouse.move(a.x, a.y)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x, b.y, { steps: 4 })
  await v.page.mouse.up()
  await keys(v, 'Delete')
  expect(await at(v)).toBe('B5')
  // the menu of the cell there, closed: the keys are still not the cell's
  await v.page.mouse.click(a.x, a.y, { button: 'right' })
  await v.page.locator('.de-ctx').waitFor()
  await keys(v, 'Escape', 'Delete')
  expect(await v.shown('B5')).toBe('')
  await settled(v, 'P19', '280')
  expect(v.errors).toEqual([])
})

test('the keys are the cells’ again once one is chosen: a click, an arrow, the Name box, Escape', async () => {
  const v = await open(await overBook())
  await drawn(v)
  await v.clickCell('P1')
  await v.clickCell('D5')
  await keys(v, 'ArrowDown', 'Delete')
  await v.waitShown('A1', '279')
  expect(await at(v)).toBe('P2')
  await v.clickCell('D5')
  await keys(v, 'Escape', 'ArrowDown')
  await v.clickCell('D5')
  await keys(v, 'Escape', 'Delete')
  await v.waitShown('A1', '278')
  await v.clickCell('D5')
  await v.typeCell('P4', '11')
  await v.waitShown('A1', '288')
  // a hidden cell can be gone to by name, and then it is meant
  await v.clickCell('D5')
  await v.page.locator('.de-fx-ref input').click()
  await v.page.keyboard.type('D5')
  await keys(v, 'Enter', 'Delete')
  await v.waitShown('A1', '287')
  // the formula bar is of the cell that is selected
  await v.clickCell('P6')
  await v.clickCell('D5')
  await v.page.locator('.de-fx-input').click()
  await v.page.keyboard.type('0')
  await keys(v, 'Enter')
  await v.waitShown('A1', '296')
  expect(v.errors).toEqual([])
})

test('a cell that can be seen is clicked as before: in an outline, beside an oval, through what is clear of a picture', async () => {
  const v = await open(await overBook())
  await drawn(v)
  let total = 280
  for (const ref of ['H12', 'C11', 'N3', 'H17', 'G5']) {
    await v.clickCell(ref)
    expect(await at(v)).toBe(ref)
    await keys(v, 'Delete')
    await v.waitShown('A1', String(--total))
  }
  // a formula being typed takes the cell under the chart, as before
  await v.clickCell('B10')
  await v.page.keyboard.type('=')
  await v.clickCell('D5')
  expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('=D5')
  await keys(v, 'Escape')
  expect(v.errors).toEqual([])
})
