/** A percentage opened for editing is one, in the cell and in the formula bar: 150% is not 1.5 (#624) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

for (const [locale, shows, half] of [['en-US', '150%', '12.5%'], ['de-DE', '150%', '12,5%']] as const)
  test(`${locale}: F2 and the formula bar show the percentage; what is changed in it stays one`, async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, locale })
    await v.page.locator('.de-ebar').first().waitFor()
    await v.typeCell('J10', '150%')
    await v.waitShown('J10', '150%')
    await v.clickCell('J10')
    const bar = v.page.locator('.de-fx-input')
    await v.page.waitForFunction((t) => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === t, shows)
    // entered as it is: nothing changes
    await v.page.keyboard.press('F2')
    expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe(shows)
    await v.page.keyboard.press('Enter')
    expect(await v.shown('J10')).toBe('150%')
    // a digit changed
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.locator('textarea.de-cell-edit').waitFor()
    await v.page.keyboard.press('ArrowLeft')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.type('5')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J10', '155%')
    // typed over: read as before, 50 is 50% and so is 0.5
    await v.typeCell('J10', '50')
    await v.waitShown('J10', '50%')
    await v.typeCell('J11', half)
    await v.clickCell('J11')
    await v.page.waitForFunction((t) => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === t, half)
    expect(await bar.inputValue()).toBe(half)
    expect(v.errors).toEqual([])
  })
