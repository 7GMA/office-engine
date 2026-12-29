/** The color behind the pages of a document (`w:background`): on the page, printed, and kept in the file (#763) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table, wordPart } from '../test/docx-builder'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const DARK = 'rgb(31, 56, 100)'
const WHITE = 'rgb(255, 255, 255)'
const BLACK = 'rgb(0, 0, 0)'

const serve = async (color: string, params = {}, body = para('Invitation'), settings = '<w:displayBackgroundShape/>') => {
  const files = { 'word/document.xml': wordPart('document', `<w:background w:color="${color}"/><w:body>${body}</w:body>`) }
  const b64 = Buffer.from(await (await bareDocx('', { settings, files })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', zoom: 1, ...params })
}

/** the color of every page, and that of the element each of the texts is in */
const look = (v: Viewer, ...find: string[]) =>
  v.page.evaluate((find) => {
    const pages = [...document.querySelectorAll('.de-page')]
    const ink = find.map((t) => {
      const w = document.createTreeWalker(pages[0], NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) if (n.nodeValue!.includes(t)) return getComputedStyle(n.parentElement!).color
    })
    return { pages: [...new Set(pages.map((p) => getComputedStyle(p).backgroundColor))], ink }
  }, find)

test('the pages have it, and automatic text is white on a dark one, but not over a light fill (#763)', async () => {
  const body = para('Invitation') + `<w:p><w:r><w:rPr><w:color w:val="FFC000"/></w:rPr><w:t>gold</w:t></w:r></w:p>` + table([['cell']], { tcPr: () => '<w:shd w:val="clear" w:fill="DDEEFF"/>' }) + `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` + para('second')
  const v = await serve('1F3864', {}, body)
  expect(await look(v, 'Invitation', 'gold', 'cell')).toEqual({ pages: [DARK], ink: [WHITE, 'rgb(255, 192, 0)', BLACK] })
  expect(v.errors).toEqual([])
})

test('a document whose settings do not have it shown keeps white pages (#763)', async () => {
  const v = await serve('1F3864', {}, undefined, '')
  expect(await look(v, 'Invitation')).toEqual({ pages: [WHITE], ink: [BLACK] })
})

test('typed in and saved, the pages keep it (#763)', async () => {
  const v = await serve('1F3864', { editable: true, onSave: true })
  await v.selectText('Invitation', 'end')
  // (the caret can be seen on the page)
  expect(await v.page.evaluate(() => getComputedStyle(getSelection()!.anchorNode!.parentElement!).caretColor)).toBe(WHITE)
  await v.page.keyboard.type(' to all')
  await v.page.waitForTimeout(200)
  expect(await look(v, 'to all')).toEqual({ pages: [DARK], ink: [WHITE] })
  const { bytes } = await v.save()
  const xml = await new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))).text('word/document.xml')
  expect(xml).toContain('<w:background w:color="1F3864"/>')
  const again = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(bytes).toString('base64')}`, name: 'again.docx' })
  expect(await look(again, 'to all')).toEqual({ pages: [DARK], ink: [WHITE] })
  expect(v.errors).toEqual([])
})

test('printed, the pages have it (#763)', async () => {
  const v = await serve('1F3864')
  await v.page.evaluate(() => {
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            const page = w.document.querySelector('.de-print-page .de-page')!
            ;(window as any).__printed = [w.getComputedStyle(page).backgroundColor, w.getComputedStyle(page.querySelector('.de-p span')!).color]
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
  expect(await v.page.evaluate(() => (window as any).__printed)).toEqual([DARK, WHITE])
})
