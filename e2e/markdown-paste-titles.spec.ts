/** Links and pictures copied from one Markdown file into another keep their titles (#541) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (name: string, md: string) => {
  const v = await viewer({ src: `gen/${name}`, name, editable: true, onSave: true }, { setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body: md, contentType: 'text/markdown' })) })
  await v.page.locator('.de-page-inner [data-pa]').first().waitFor()
  return v
}

test('copied in one file, pasted and saved in the other', async () => {
  const a = await open('a.md', '[site](http://e.example "Title") and ![logo](i/l.png "Picture title") here\n')
  await a.selectText('site', 'start')
  await a.page.keyboard.press('Shift+End')
  await a.page.waitForTimeout(150)
  const html = await a.page.evaluate(() => {
    const data = new DataTransfer()
    ;(document.activeElement ?? document.body).dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true, composed: true }))
    return data.getData('text/html')
  })
  expect(html).toContain('title="Title"')
  const b = await open('b.md', 'to\n\nend\n')
  await b.selectText('end', 'end')
  await b.page.evaluate((h) => {
    const data = new DataTransfer()
    data.setData('text/html', h)
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true, composed: true }))
  }, html)
  await b.page.getByText('site').waitFor()
  await b.page.waitForTimeout(200)
  expect((await b.save()).bytes.toString()).toBe('to\n\nend[site](http://e.example "Title") and ![logo](i/l.png "Picture title") here\n')
  expect([...a.errors, ...b.errors]).toEqual([])
})
