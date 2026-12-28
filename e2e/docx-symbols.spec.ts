/** Inserted symbols (w:sym) in the page: shown, copied and saved (#330) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'

useBrowser()

test('inserted symbols show as the characters they are; the file keeps font and code (#330)', async () => {
  const sym = (font: string, char: string) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`
  const blob = await bareDocx(`<w:p><w:r><w:t xml:space="preserve">Signed </w:t></w:r>${sym('Wingdings', 'F0FE')}${sym('Wingdings', 'F0E0')}${sym('Symbol', 'F061')}${sym('Symbol', 'F0B3')}<w:r><w:t xml:space="preserve"> end</w:t></w:r></w:p>${para('After')}`)
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const line = v.page.locator('.de-page .de-p').first()
  expect(await line.innerText()).toBe('Signed ☑➔α≥ end')
  // one of them is one step of Backspace
  await v.selectText(' end', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.type('!')
  await v.page.waitForTimeout(300)
  expect(await line.innerText()).toBe('Signed ☑➔α! end')
  expect((await v.downloadAs('Plain text')).text).toContain('Signed ☑➔α! end')
  const xml = await (await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')
  expect([...xml.matchAll(/<w:sym [^>]*>/g)].map((m) => m[0])).toEqual(['<w:sym w:font="Wingdings" w:char="F0FE"/>', '<w:sym w:font="Wingdings" w:char="F0E0"/>', '<w:sym w:font="Symbol" w:char="F061"/>'])
  expect(v.errors).toEqual([])
})
