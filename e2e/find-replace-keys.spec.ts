/** the keyboard after a replace in the Find bar (#360): the buttons that ran out of matches do not take it away */
import { describe, expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const focused = (v: Viewer) => v.page.evaluate(() => document.activeElement?.getAttribute('aria-label') ?? document.activeElement?.tagName)
const bar = (v: Viewer) => v.page.locator('.de-find')
const count = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text)

async function sheet() {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows([['cat', 'dog', 'cat']]) }] })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'b.xlsx', editable: true })
  await v.clickCell('A1')
  await v.page.keyboard.press('Control+h')
  await v.page.keyboard.type('cat')
  await count(v, '1 / 2')
  await v.page.getByLabel('Replace with').fill('ox')
  return v
}

describe('Find and Replace in a sheet', () => {
  test('All says how many cells it changed, also that it changed none (#851)', async () => {
    const v = await sheet()
    const toast = v.page.locator('.de-toast')
    await bar(v).getByText('All', { exact: true }).click()
    await toast.getByText('2 cells changed.', { exact: true }).waitFor()
    expect(await toast.getAttribute('role')).toBe('status')
    await bar(v).getByLabel('Find', { exact: true }).fill('dog')
    await count(v, '1 / 1')
    await v.page.getByLabel('Replace with').fill('dog')
    await bar(v).getByText('All', { exact: true }).click()
    await toast.getByText('No cell was changed.', { exact: true }).waitFor()
    expect(v.errors).toEqual([])
  })
  test('after All: Ctrl+Z takes the replacements back, with Shift it makes them again, Escape closes the bar', async () => {
    const v = await sheet()
    await bar(v).getByText('All', { exact: true }).click()
    await v.waitShown('C1', 'ox')
    await count(v, '0 / 0')
    expect(await focused(v)).toBe('Find')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('A1', 'cat')
    await v.waitShown('C1', 'cat')
    await v.page.keyboard.press('ControlOrMeta+Shift+z')
    await v.waitShown('A1', 'ox')
    await v.page.keyboard.press('Escape')
    await bar(v).waitFor({ state: 'detached' })
    // and the keys are the sheet's again
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('A1', 'cat')
    expect(v.errors).toEqual([])
  })

  test('after the last match is replaced one by one, from the keyboard', async () => {
    const v = await sheet()
    await bar(v).getByText('Replace', { exact: true }).focus()
    await v.page.keyboard.press('Space')
    await count(v, '1 / 1')
    await v.page.keyboard.press('Space')
    await count(v, '0 / 0')
    expect(await focused(v)).toBe('Find')
    await v.page.keyboard.press('ControlOrMeta+z')
    await count(v, '1 / 1')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('A1', 'cat')
    await v.waitShown('C1', 'cat')
    await v.page.keyboard.press('Escape')
    await bar(v).waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
  })

  test('what is typed in the bar after a replace has its own undo: the sheet stays', async () => {
    const v = await sheet()
    await bar(v).getByText('All', { exact: true }).click()
    await count(v, '0 / 0')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('dog')
    await count(v, '1 / 1')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    expect(await v.shown('A1')).toBe('ox')
    expect(await v.page.getByLabel('Find', { exact: true }).inputValue()).not.toBe('dog')
    expect(v.errors).toEqual([])
  })
})

describe('Find and Replace in a document', () => {
  test('after All: Ctrl+Z undoes, Escape closes the bar and gives the keyboard back to the text', async () => {
    const blob = await parasToDocx([{ runs: [{ text: 'one cat here' }] }, { runs: [{ text: 'no match' }] }])
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.docx', editable: true })
    await v.selectText('no match', 'end')
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.keyboard.type('cat')
    await count(v, '1 / 1')
    await v.btn('Replace').click()
    await v.page.getByLabel('Replace with').fill('ox')
    await bar(v).getByText('All', { exact: true }).click()
    await count(v, '0 / 0')
    expect(await v.pagesText()).toContain('one ox here')
    expect(await focused(v)).toBe('Find')
    await v.page.keyboard.press('ControlOrMeta+z')
    await count(v, '1 / 1')
    expect(await v.pagesText()).toContain('one cat here')
    await v.page.keyboard.press('ControlOrMeta+Shift+z')
    await count(v, '0 / 0')
    await v.page.keyboard.press('Escape')
    await bar(v).waitFor({ state: 'detached' })
    // the caret is behind the word put in
    await v.page.keyboard.type('!')
    await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-pages')?.innerText.includes('one ox! here'))
    expect(v.errors).toEqual([])
  })
})
