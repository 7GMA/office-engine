/** Cells, paragraphs and words shaded with a pattern (#776) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('patterns are shown as the mix of their colors, automatic text over a dark one is white; the file keeps them (#776)', async () => {
  const shd = (val: string, color = 'auto', fill = 'auto') => `<w:shd w:val="${val}" w:color="${color}" w:fill="${fill}"/>`
  const cells = [shd('pct10'), shd('pct80'), shd('pct50', 'FF0000', 'FFFF00')]
  const body = table([['light', 'dark', 'orange']], { tcPr: (_, c) => cells[c] }) + para('shaded', shd('pct20')) + `<w:p><w:r><w:rPr>${shd('pct25')}</w:rPr><w:t>word</w:t></w:r></w:p>`
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  /** what is behind a text, and its color */
  const look = (text: string) =>
    v.page.evaluate((t) => {
      const walk = document.createTreeWalker(document.querySelector('.de-page')!, NodeFilter.SHOW_TEXT)
      while (walk.nextNode()) if (walk.currentNode.textContent === t) break
      let el = walk.currentNode.parentElement
      const ink = getComputedStyle(el!).color
      while (el && getComputedStyle(el).backgroundColor === 'rgba(0, 0, 0, 0)') el = el.parentElement
      return [getComputedStyle(el!).backgroundColor, ink]
    }, text)
  const [black, white] = ['rgb(0, 0, 0)', 'rgb(255, 255, 255)']
  expect(await look('light')).toEqual(['rgb(230, 230, 230)', black])
  expect(await look('dark')).toEqual(['rgb(51, 51, 51)', white])
  expect(await look('orange')).toEqual(['rgb(255, 128, 0)', black])
  expect(await look('shaded')).toEqual(['rgb(204, 204, 204)', black])
  expect(await look('word')).toEqual(['rgb(191, 191, 191)', black])

  await v.selectText('light', 'end')
  await v.page.keyboard.type('er')
  await v.page.waitForFunction(() => document.querySelector('.de-page')!.textContent!.includes('lighter'))
  const { ZipArchive } = await import('../src/core/zip')
  const { BlobSource } = await import('../src/core/source')
  const xml = await (await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes])))).text('word/document.xml')
  expect(xml).toContain('lighter')
  for (const c of [...cells, shd('pct20'), shd('pct25')]) expect(xml).toContain(c)
  expect(v.errors).toEqual([])
})
