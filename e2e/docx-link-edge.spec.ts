/** Text typed at the edge of a link */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer } from './harness'

useBrowser()

const serve = async (body: string, params = {}, parts = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}

test('text typed after a link is not in it, and looks like the text around (#220)', async () => {
  const v = await serve(
    '<w:p><w:r><w:t xml:space="preserve">Read it </w:t></w:r><w:hyperlink r:id="rId50"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>here</w:t></w:r></w:hyperlink></w:p>',
    {},
    {
      styles: '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>',
      rels: '<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>',
    },
  )
  await v.selectText('here', 'end')
  await v.page.keyboard.type(' today')
  const looks = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner [data-pa] [data-o]')].map((e) => [e.textContent, getComputedStyle(e).color, getComputedStyle(e).textDecorationLine]))
  const want = [['Read it ', 'rgb(0, 0, 0)', 'none'], ['here', 'rgb(5, 99, 193)', 'underline'], [' today', 'rgb(0, 0, 0)', 'none']]
  expect(await looks()).toEqual(want)
  await v.page.waitForTimeout(400)
  expect(await looks()).toEqual(want)
  // the end of the link corrected: still the link; the caret put back behind it: not
  await v.selectText('here', 'end')
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.type('re', { delay: 40 })
  await v.page.waitForTimeout(200)
  expect(await looks()).toEqual(want)
  // (also with an input method, as Vietnamese is typed)
  await v.page.keyboard.press('Backspace')
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'e', selectionStart: 1, selectionEnd: 1 })
  await v.page.waitForTimeout(60)
  await cdp.send('Input.imeSetComposition', { text: 'ê', selectionStart: 1, selectionEnd: 1 })
  await v.page.waitForTimeout(60)
  await cdp.send('Input.insertText', { text: 'ê' })
  await v.page.waitForTimeout(200)
  expect((await looks()).map((x) => x[0])).toEqual(['Read it ', 'herê', ' today'])
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('ArrowLeft')
  await v.page.waitForTimeout(60)
  await v.page.keyboard.press('ArrowRight')
  await v.page.waitForTimeout(60)
  await v.page.keyboard.type('e')
  const now = await looks()
  expect(now.map((x) => x[0]).join('|')).toMatch(/^Read it \|her\|e\|? today$/)
  expect(now.slice(2).every((x) => x[2] === 'none')).toBe(true)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect((await looks()).map((x) => x[0])).toEqual(['Read it ', 'herê', ' today'])
  // the toolbar tells the look of what is typed: not underlined behind the link, underlined in it and at an end put right
  const underline = async () => (await v.page.waitForTimeout(200), v.btn('Underline').getAttribute('aria-pressed'))
  await v.selectText('herê', 'end')
  expect(await underline()).toBe('false')
  await v.page.keyboard.press('Backspace')
  expect(await underline()).toBe('true')
  await v.page.keyboard.type('ê')
  await v.page.waitForTimeout(200)
  await v.selectText('herê', 'start')
  await v.page.waitForTimeout(60)
  await v.selectText('herê', 'end')
  expect(await underline()).toBe('false')
  await v.page.keyboard.press('ControlOrMeta+u')
  expect(await underline()).toBe('true')
  await v.page.keyboard.type('!')
  expect(await looks()).toEqual([['Read it ', 'rgb(0, 0, 0)', 'none'], ['herê', 'rgb(5, 99, 193)', 'underline'], ['!', 'rgb(0, 0, 0)', 'underline'], [' today', 'rgb(0, 0, 0)', 'none']])
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(200)
  const [p] = await docxParas((await v.save()).bytes)
  expect(runsOf(p).map((r) => [r.text, r.href])).toEqual([['Read it ', undefined], ['herê', 'https://example.com/'], [' today', undefined]])
  expect(v.errors).toEqual([])
})
