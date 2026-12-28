/** A footnote with a mark of its own in place of a number (#314) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { docxParas, useBrowser, viewer } from './harness'

useBrowser()

test('the mark alone is shown, and the caret goes past it (#314)', async () => {
  const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
  const ref = (id: number, own = '') => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference${own ? ' w:customMarkFollows="1"' : ''} w:id="${id}"/>${own ? `<w:t>${own}</w:t>` : ''}</w:r>`
  const b64 = Buffer.from(await (await bareDocx(`<w:p>${t('First')}${ref(1)}${t(' starred')}${ref(2, '†')}${t(' second')}${ref(3)}${t(' end')}</w:p>`)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const shows = (text: string) => v.page.waitForFunction((want) => document.querySelector('[data-pa="0"]')?.textContent?.replaceAll('\u00a0', ' ') === want, text, { timeout: 10_000 })
  await shows('First1 starred† second2 end')
  // (the mark is one step for the caret: what is typed after it stands after it)
  await v.selectText('starred', 'end')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('!')
  await shows('First1 starred†! second2 end')
  // two presses take the "!" and the note
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Backspace')
  await shows('First1 starred second2 end')
  await v.page.keyboard.type('.')
  await shows('First1 starred. second2 end')
  const p = (await docxParas((await v.save()).bytes))[0]
  expect(p.runs.map((r) => ('text' in r ? r.text : '')).join('')).toBe('First1 starred. second2 end')
  expect(v.errors).toEqual([])
})

test('Track changes on: Backspace strikes the mark with its note, then goes on before it (#314)', async () => {
  const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
  const ref = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>**</w:t></w:r>'
  const b64 = Buffer.from(await (await bareDocx(`<w:p>${t('One')}${ref}${t(' two')}</w:p>`)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.btn('Track changes').click()
  /** the letters struck out, and those that are not */
  const letters = () =>
    v.page.evaluate(() => {
      const out = ['', '']
      const walker = document.createTreeWalker(document.querySelector('[data-pa="0"]')!, NodeFilter.SHOW_TEXT)
      for (let n = walker.nextNode(); n; n = walker.nextNode()) out[n.parentElement!.closest('[data-tc="del"]') ? 0 : 1] += n.textContent!.replaceAll('\u00a0', ' ')
      return out.join('|')
    })
  const press = async (key: string, want: string) => {
    await v.page.keyboard.press(key)
    for (let i = 0; i < 40 && (await letters()) !== want; i++) await v.page.waitForTimeout(50)
    expect(await letters()).toBe(want)
    await v.page.waitForTimeout(100)
  }
  await v.selectText(' two', 'start')
  await press('Backspace', '*|One* two')
  await press('Backspace', '**|One two')
  // (the mark is struck out: no box stands beside it for the reference, which shows nothing)
  expect(await v.page.locator('[data-pa="0"] [data-obj][data-tc="del"]').evaluateAll((els) => els.map((e) => getComputedStyle(e).outlineStyle))).toEqual(['none'])
  await press('Backspace', 'e**|On two')
  await press('ControlOrMeta+z', '**|One two')
  await press('ControlOrMeta+z', '*|One* two')
  await press('ControlOrMeta+z', '|One** two')
  await v.selectText('One', 'end')
  await press('Delete', '*|One* two')
  await press('Delete', '**|One two')
  await press('Delete', '** |Onetwo')
  const xml = (await docxParas((await v.save()).bytes))[0]
  expect(xml.runs.map((r) => (r.tc?.k === 'del' ? '~' : '') + (r.t === 'ref' ? '^' : 'text' in r ? r.text : '')).join('')).toBe('One~^~**~ two')
  expect(v.errors).toEqual([])
})
