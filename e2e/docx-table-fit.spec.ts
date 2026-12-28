import { expect, test } from 'bun:test'
import type { Table } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const cell = (text: string, w: number) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/></w:tcPr>${para(text)}</w:tc>`
const doc = () =>
  bareDocx(
    `${para('before')}<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid><w:tr>${cell('Description of item', 3750)}${cell('Amount 1234.5', 1250)}</w:tr></w:tbl>${para('after')}`,
  )

/** the widths of the first row's cells, as shares of the text's width */
const shares = (v: Viewer) =>
  v.page.evaluate(() => {
    const text = document.querySelector('.de-page .de-p')!.getBoundingClientRect().width
    return [...document.querySelectorAll('.de-page tr:first-child td')].map((td) => +(td.getBoundingClientRect().width / text).toFixed(2))
  })
const savedCols = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).find((b): b is Table => b.t === 'tbl')!

test('a table whose grid holds placeholders is as wide as it says, and gets a grid when it is changed (#317)', async () => {
  const b64 = Buffer.from(await (await doc()).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.page.locator('.de-page td').first().waitFor()
  expect(await shares(v)).toEqual([0.75, 0.25])

  // the edge between the columns, a quarter of the text to the left
  const text = (await v.page.locator('.de-page .de-p').first().boundingBox())!.width
  const box = (await v.page.locator('.de-col-resize').first().boundingBox())!
  await v.page.mouse.move(box.x + box.width / 2, box.y + 5)
  await v.page.mouse.down()
  await v.page.mouse.move(box.x + box.width / 2 - text / 4, box.y + 5, { steps: 6 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(200)
  expect(await shares(v)).toEqual([0.5, 0.5])
  const t = await savedCols(v)
  expect(t.fit).toBeUndefined()
  for (const w of t.cols) expect(Math.abs(w - 234)).toBeLessThan(3)

  // undone: as the file had it
  await v.selectText('Description', 'end')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect(await shares(v)).toEqual([0.75, 0.25])
  expect((await savedCols(v)).cols).toEqual([5, 5])
  // a column put in: the table keeps its width
  await v.selectText('Description', 'end')
  await v.page.locator('.de-page td', { hasText: 'Description' }).click({ button: 'right' })
  await v.page.getByText('Insert column right').click()
  await v.page.waitForTimeout(200)
  const now = await shares(v)
  expect(now.length).toBe(3)
  expect(Math.abs(now[0] + now[1] + now[2] - 1)).toBeLessThan(0.02)
  expect(v.errors).toEqual([])
})
