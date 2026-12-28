/** The names of a workbook in a formula being typed */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const serve = async (blob: Blob, name: string, editable: boolean) => {
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name, editable })
}

test('Enter enters a formula that ends in a defined name; Tab and the arrows complete (#414)', async () => {
  const def = (name: string, ref: string, more = '') => `<definedName name="${name}"${more}>Sheet1!${ref}</definedName>`
  const v = await serve(
    await book({ sheets: [{ name: 'Sheet1', rows: rows([[0.2], [150], [30]]) }], names: def('Rate', '$A$1') + def('Price', '$A$2') + def('Days', '$A$3') + def('C6_Sales', '$A$3') + def('RateHidden', '$A$1', ' hidden="1"') }),
    'names.xlsx',
    true,
  )
  const editor = v.page.locator('textarea.de-cell-edit')
  const names = () => v.page.locator('.de-fassist .de-fsug-name').allInnerTexts()
  const typed = async (ref: string, text: string) => {
    await v.clickCell(ref)
    await v.page.keyboard.type(text)
    await v.page.locator('.de-fassist').waitFor()
  }
  for (const [ref, text, shown] of [['C1', '=A2*Rate', '30'], ['C2', '=1+Price', '151'], ['C3', '=days', '30']]) {
    await typed(ref, text)
    await v.page.keyboard.press('Enter')
    await v.waitShown(ref, shown)
    expect(await editor.count()).toBe(0)
  }
  // the name first, what it stands for under it, the function of that name after it; no hidden name
  await typed('C4', '=A2*Rate')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-fsug').length === 2)
  expect(await names()).toEqual(['Rate', 'RATE'])
  expect(await v.page.locator('.de-fsug.on .de-fsug-desc').innerText()).toBe('Sheet1!$A$1')
  // Tab on a whole name enters the cell too
  await v.page.keyboard.press('Tab')
  await v.waitShown('C4', '30')
  // Tab completes a part of one, and nothing is offered after it
  await typed('C5', '=A2*Rat')
  await v.page.keyboard.press('Tab')
  expect(await editor.inputValue()).toBe('=A2*Rate')
  expect(await v.page.locator('.de-fassist').count()).toBe(0)
  await v.page.keyboard.press('Enter')
  await v.waitShown('C5', '30')
  // a reference pointed at with the arrows is no word: they go on pointing, beside a name that starts like it
  await v.clickCell('C7')
  await v.page.keyboard.type('=')
  await v.page.keyboard.press('ArrowUp')
  expect(await editor.inputValue()).toBe('=C6')
  await v.page.keyboard.press('ArrowUp')
  expect(await editor.inputValue()).toBe('=C5')
  expect(await names()).toEqual([])
  await v.page.keyboard.press('Enter')
  await v.waitShown('C7', '30')
  // a function the arrows went to: Enter takes it; the pointer resting on the list is no choice
  await typed('C6', '=A2*Rate')
  await v.page.keyboard.press('ArrowDown')
  await v.page.keyboard.press('Enter')
  expect(await editor.inputValue()).toBe('=A2*RATE(')
  await v.page.keyboard.press('Escape')
  await typed('C6', '=Days')
  await v.page.locator('.de-fsug').nth(1).hover()
  await v.page.keyboard.press('Enter')
  await v.waitShown('C6', '30')
  expect(v.errors).toEqual([])
})

test('a reference typed is no start of a name, and a table keeps its column (#414)', async () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const def = (name: string, ref: string) => `<definedName name="${name}">Sheet1!${ref}</definedName>`
  const v = await serve(
    await book({
      sheets: [{ name: 'Sheet1', rows: rows([['Qty'], [150], [30]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      names: def('A2_total', '$A$3') + def('A3_Sales', '$A$2'),
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      parts: {
        'xl/tables/table1.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:A3" totalsRowShown="0"><autoFilter ref="A1:A3"/><tableColumns count="1"><tableColumn id="1" name="Qty"/></tableColumns></table>',
        'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      },
    }),
    'names.xlsx',
    true,
  )
  const editor = v.page.locator('textarea.de-cell-edit')
  const offered = v.page.locator('.de-fsug')
  // (the names are there: one is offered)
  await v.clickCell('C1')
  await v.page.keyboard.type('=A2_')
  await offered.waitFor()
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('Escape')
  for (const [ref, text, key, shown] of [['C1', '=A2', 'Tab', '150'], ['C2', '=A3', 'ArrowDown', '30'], ['C3', '=A2+A3', 'Tab', '180']]) {
    await v.clickCell(ref)
    await v.page.keyboard.type(text)
    expect(await offered.count()).toBe(0)
    await v.page.keyboard.press(key)
    await v.waitShown(ref, shown)
    expect(await editor.count()).toBe(0)
  }
  // a function that looks like a reference is still offered
  await v.clickCell('C4')
  await v.page.keyboard.type('=log10')
  await v.page.keyboard.press('Tab')
  expect(await editor.inputValue()).toBe('=LOG10(')
  await v.page.keyboard.press('Escape')
  // the caret in the name of the table
  await v.clickCell('C5')
  await v.page.keyboard.type('=SUM(Table1[Qty])')
  await v.page.keyboard.press('Enter')
  await v.waitShown('C5', '180')
  await v.clickCell('C5')
  await v.page.keyboard.press('F2')
  await editor.waitFor()
  for (let i = 0; i < 9; i++) await v.page.keyboard.press('ArrowLeft')
  expect(await editor.evaluate((el: HTMLTextAreaElement) => el.value.slice(0, el.selectionStart))).toBe('=SUM(Tab')
  expect(await offered.count()).toBe(0)
  await v.page.keyboard.press('Tab')
  expect(await editor.count()).toBe(0)
  await v.clickCell('C5')
  await v.page.keyboard.press('F2')
  await editor.waitFor()
  expect(await editor.inputValue()).toBe('=SUM(Table1[Qty])')
  await v.page.keyboard.press('Escape')
  expect(v.errors).toEqual([])
})
