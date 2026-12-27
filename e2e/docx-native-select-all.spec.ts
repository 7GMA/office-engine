/** The browser's own select-all in the Word editor: the selection menu of a phone, Edit > Select All (#447). No key press tells of it. */
import { expect, test } from 'bun:test'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const LINES = ['Alpha beta', 'Second line', 'Third part']

/** the sample in edit mode with `lines` in place of its text, the caret in the first of them */
async function open(lines = LINES) {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.locator('.de-page-inner').first().click()
  await v.page.keyboard.press('ControlOrMeta+a')
  for (const [k, line] of lines.entries()) {
    if (k) await v.page.keyboard.press('Enter')
    await v.page.keyboard.insertText(line)
  }
  await v.page.waitForTimeout(400)
  // back to the start: only the pages near the place shown are drawn, and that is the last line now
  await v.page.evaluate(() => void (document.querySelector('.de-scroll')!.scrollTop = 0))
  await v.page.locator('.de-pages [data-pa]', { hasText: lines[0] }).first().waitFor()
  await v.page.waitForTimeout(400)
  await v.page.locator('.de-pages [data-pa]').first().click({ position: { x: 20, y: 8 } })
  await v.page.waitForTimeout(200)
  return v
}
/** the browser's own command, as the entry in a menu runs it */
const selectAll = async (v: Viewer) => {
  await v.page.evaluate(() => document.execCommand('selectAll'))
  await v.page.waitForTimeout(200)
}
const texts = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map(paraText)

test('Backspace empties the document, and one undo brings it back', async () => {
  const v = await open()
  await selectAll(v)
  expect(await v.page.evaluate(() => getSelection()!.toString())).toContain('Alpha beta\nSecond line\nThird part')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  expect(await texts(v)).toEqual([''])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect(await texts(v)).toEqual(LINES)
  expect(v.errors).toEqual([])
})

test('typing replaces the document', async () => {
  const v = await open()
  await selectAll(v)
  await v.page.keyboard.type('X')
  await v.page.waitForTimeout(300)
  expect(await texts(v)).toEqual(['X'])
  expect((await v.pagesText()).trim()).toContain('X')
  expect(v.errors).toEqual([])
})

test('a deletion in the same task as the select-all takes the whole document too', async () => {
  const v = await open()
  await v.page.evaluate(() => {
    document.execCommand('selectAll')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'deleteContentBackward', bubbles: true, cancelable: true, composed: true }))
  })
  await v.page.waitForTimeout(300)
  expect(await texts(v)).toEqual([''])
  expect(v.errors).toEqual([])
})

test('composing replaces the document, on the page and in the file', async () => {
  const v = await open()
  await selectAll(v)
  const cdp = await v.page.context().newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'X', selectionStart: 1, selectionEnd: 1 })
  await cdp.send('Input.insertText', { text: 'X' })
  await v.page.waitForTimeout(400)
  expect(await v.pagesText()).toContain('X')
  expect(await v.pagesText()).not.toContain('Second')
  expect(await texts(v)).toEqual(['X'])
  expect(v.errors).toEqual([])
})

test('a document longer than the pages drawn is taken whole', async () => {
  const v = await open(Array.from({ length: 400 }, (_, k) => `Line ${k}`))
  expect(await v.page.locator('[data-pa]', { hasText: 'Line 200' }).count()).toBe(0)
  await selectAll(v)
  await v.page.keyboard.type('X')
  await v.page.waitForTimeout(400)
  expect(await texts(v)).toEqual(['X'])
  expect(v.errors).toEqual([])
})

test('a press beside the page, moved into it, is no select-all', async () => {
  const v = await open()
  const root = (await v.page.locator('.de-pages').boundingBox())!
  const line = (await v.page.locator('.de-pages [data-pa]').nth(1).boundingBox())!
  await v.page.mouse.move(root.x + 3, line.y + line.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(line.x + 400, line.y + line.height / 2, { steps: 5 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(200)
  await v.page.keyboard.type('X')
  await v.page.waitForTimeout(300)
  // (the letter goes to the caret, wherever the browser put it: no line is lost)
  expect((await texts(v)).map((line) => line.replace('X', ''))).toEqual(LINES)
  expect(v.errors).toEqual([])
})
