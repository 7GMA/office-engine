/** Table rows with `w:tblHeader w:val="0"`, which are no header rows (#664) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('a first row that says it is no header row is not shown again on the next page (#664)', async () => {
  const open = async (val: string) => {
    const body = para('Intro') + table(Array.from({ length: 70 }, (_, i) => [`r${i}`, 'x']), { trPr: (r) => (r ? '<w:tblHeader w:val="0"/>' : `<w:tblHeader w:val="${val}"/>`) })
    const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx' })
    await v.page.waitForFunction(() => /Page 1 of 2/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''))
    const firstRow = async (page: number) => (await v.page.locator(`.de-page[data-page="${page}"] tr`).first().textContent())!
    const first = [await firstRow(1)]
    await v.page.evaluate(() => (document.querySelector('.de-scroll')!.scrollTop = 1e6))
    first.push(await firstRow(2))
    expect(v.errors).toEqual([])
    return first
  }
  expect(await open('1')).toEqual(['r0x', 'r0x'])
  const [one, two] = await open('0')
  expect(one).toBe('r0x')
  expect(two).toMatch(/^r[1-9]\d*x$/)
})
