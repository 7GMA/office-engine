/** Footnotes of a Markdown file (#841) in the view: the list below the pages, the ways between a mark and its note, editing and downloads. */
import { readFile } from 'node:fs/promises'
import { expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const filler = Array.from({ length: 60 }, (_, i) => `Line ${i}.\n`).join('\n')
const MD = `# Report[^h]\n\nOne sentence.[^a] And **bold[^b]**, again[^a].\n\n- item\n\nEnd[^none]\n\n[^a]: The *note* with [a link](https://example.com).\n\n    A second paragraph.\n[^h]: On the heading.\n[^b]: The zebra.\n`
const LONG = `First.[^x]\n\n${filler}\nLast.[^y]\n\n[^x]: note of the first.\n[^y]: note of the last.\n`

const open = (md: string, params: Record<string, string | boolean> = {}) =>
  viewer({ src: 'gen/a.md', name: 'a.md', controller: true, ...params }, {
    viewport: { width: 1000, height: 700 },
    setup: async (v) => {
      await v.page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
      await v.page.route('**/gen/a.md', (r) => r.fulfill({ body: md, contentType: 'text/markdown' }))
    },
  })
const EDIT = { editable: true, onSave: true }
const listed = async (v: Viewer) => (await v.page.locator('.de-footnote').allInnerTexts()).map((t) => t.replace(/\s+/g, ' ').trim())
/** the notes listed are `want` (their numbers follow an edit a moment later) */
const lists = async (v: Viewer, want: string[]) => {
  for (let k = 0; k < 40 && JSON.stringify(await listed(v)) !== JSON.stringify(want); k++) await v.page.waitForTimeout(50)
  expect(await listed(v)).toEqual(want)
}
async function download(v: Viewer, action: string) {
  const [d] = await Promise.all([v.page.waitForEvent('download'), v.page.evaluate((a) => void window.__ctl.fileAction(a as 'text:md'), action)])
  return (await readFile((await d.path())!)).toString()
}
/** whether the element is in the part of the document that is seen */
const seen = (v: Viewer, css: string) =>
  v.page.waitForFunction((css) => {
    const r = document.querySelector(css)?.getBoundingClientRect()
    const box = document.querySelector('.de-scroll')!.getBoundingClientRect()
    return !!r && r.top >= box.top && r.bottom <= box.bottom
  }, css)

test('the marks are numbers, and the notes stand below the last page', async () => {
  const v = await open(MD)
  await lists(v, ['1 On the heading.', '2 The note with a link. A second paragraph.', '3 The zebra.'])
  expect(await v.pagesText()).toContain('One sentence.2 And bold3, again2.')
  expect(await v.pagesText()).toContain('End[^none]')
  expect(await v.pagesText()).not.toContain('zebra')
  for (const zoom of [0.5, 1.5]) {
    await v.page.evaluate((z) => window.__ctl.setZoom(z), zoom)
    await v.page.waitForFunction((w) => Math.abs(document.querySelector('.de-footnotes')!.getBoundingClientRect().width - w) < 1, 816 * zoom)
    const [page, notes] = await v.page.evaluate(() => ['.de-page', '.de-footnotes'].map((s) => document.querySelector(s)!.getBoundingClientRect().toJSON()))
    expect(Math.abs(notes.left - page.left)).toBeLessThan(1)
    expect(notes.top).toBeGreaterThan(page.bottom)
    // (the view scrolls to its end)
    await v.page.evaluate(() => { document.querySelector('.de-scroll')!.scrollTop = 1e6 })
    await seen(v, '.de-footnote:last-child')
  }
  expect(v.errors).toEqual([])
})

test('a mark leads to its note and the number of a note back to its mark, by click and by key', async () => {
  const v = await open(LONG)
  await v.page.locator('a[data-note-to="1"]').click()
  await seen(v, '[data-footnote="1"]')
  // (the keyboard goes along: Enter again and again goes there and back)
  await v.page.waitForFunction(() => document.activeElement?.matches('[data-footnote="1"] button'))
  await v.page.keyboard.press('Enter')
  await seen(v, 'a[data-note-to="1"]')
  await v.page.waitForFunction(() => document.activeElement?.matches('a[data-note-to="1"]'))
  await v.page.keyboard.press('Enter')
  await seen(v, '[data-footnote="1"]')
  await v.page.locator('[data-footnote="2"] button').click()
  await seen(v, 'a[data-note-to="2"]')
  expect(v.errors).toEqual([])
})

test('a link to a heading in the text of a note goes there, by click and by key', async () => {
  for (const params of [{}, EDIT]) {
    const v = await open(`# Top part\n\n${filler}\n## The *end* part\n\nLast.[^y]\n\n[^y]: See [the top](#top-part).\n`, params)
    for (const key of [false, true]) {
      await v.page.evaluate(() => { document.querySelector('.de-scroll')!.scrollTop = 1e6 })
      await seen(v, '.de-footnote')
      const link = v.page.locator('.de-footnote a[data-anchor]')
      if (key) await link.press('Enter')
      else await link.click()
      await seen(v, '.de-page [data-pa="0"]')
    }
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})

test('back from a note while editing: the caret is behind the mark, and text goes in there', async () => {
  const v = await open(MD, EDIT)
  await v.page.locator('[data-footnote="1"] button').click()
  await v.page.waitForFunction(() => document.activeElement?.closest('.de-pages'))
  await v.page.keyboard.type('Z')
  await v.page.waitForFunction(() => /^Report1Z/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await download(v, 'text:md')).toBe(MD.replace('# Report[^h]', '# Report[^h]Z'))
  expect(v.errors).toEqual([])
})

test('Find comes to the text of a note', async () => {
  const v = await open(LONG)
  await v.page.locator('.de-footnotes').waitFor({ state: 'attached' })
  await v.page.evaluate(() => document.querySelector<HTMLElement>('.de-scroll')!.focus())
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.locator('.de-find input').first().fill('of the last')
  await v.page.locator('.de-find input').first().press('Enter')
  await seen(v, '[data-footnote="2"]')
  expect(await v.page.locator('.de-find').innerText()).toMatch(/1\s*\/\s*1/)
  expect(v.errors).toEqual([])
})

test('everything selected while reading has the notes', async () => {
  const v = await open(MD)
  await v.page.locator('.de-footnotes').waitFor({ state: 'attached' })
  await v.page.locator('.de-page .de-p').first().click()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.page.waitForTimeout(200)
  expect(await v.page.evaluate(() => navigator.clipboard.readText())).toMatch(/One sentence\.2[^]*End\[\^none\][^]*On the heading\.[^]*The zebra\./)
})

test('a mark deleted takes its note along, and undo brings both back; the list stays while text is typed', async () => {
  const v = await open(MD, EDIT)
  await v.page.locator('.de-footnotes').waitFor({ state: 'attached' })
  await v.page.evaluate(() => void ((window as unknown as { __n: Element | null }).__n = document.querySelector('.de-footnotes')))
  await v.selectText('item', 'end')
  await v.page.keyboard.type(' more')
  await v.page.waitForFunction(() => /item more/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await v.page.evaluate(() => (window as unknown as { __n: Element | null }).__n === document.querySelector('.de-footnotes'))).toBe(true)
  await v.selectText('Report', 'end')
  await v.page.keyboard.press('Delete')
  await lists(v, ['1 The note with a link. A second paragraph.', '2 The zebra.'])
  expect(await download(v, 'text:md')).toBe(MD.replace('[^h]', '').replace('[^h]: On the heading.\n', '').replace('item', 'item more'))
  await v.btn('Undo').click()
  await lists(v, ['1 On the heading.', '2 The note with a link. A second paragraph.', '3 The zebra.'])
  expect(await download(v, 'text:md')).toBe(MD.replace('item', 'item more'))
  expect(v.errors).toEqual([])
})

test('a sentence cut and pasted elsewhere, or copied, keeps its footnote', async () => {
  const v = await open(MD, EDIT)
  await v.selectText('One sentence.')
  await v.page.keyboard.press('Shift+ArrowRight')
  await v.page.keyboard.press('ControlOrMeta+x')
  // (the caret is put back where the text was once that is drawn: a selection made before is lost)
  await v.page.waitForFunction(() => !/One sentence/.test(document.querySelector('.de-pages')!.textContent!))
  await v.page.waitForTimeout(150)
  await v.selectText('item', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => /itemOne sentence\.\d/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await download(v, 'text:md')).toBe(MD.replace('One sentence.[^a] And', 'And').replace('item', 'itemOne sentence.[^a]'))
  await v.selectText('End', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => /EndOne sentence\.\d/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await download(v, 'text:md')).toContain('EndOne sentence.[^a][^none]')
  expect(await v.page.locator('.de-footnote').count()).toBe(3)
  expect(v.errors).toEqual([])
})

test('downloads have each note once', async () => {
  const v = await open(MD)
  await v.page.locator('.de-footnotes').waitFor({ state: 'attached' })
  for (const action of ['text:txt', 'html']) {
    const text = await download(v, action)
    expect(text.match(/On the heading\./g)).toHaveLength(1)
    expect(text.match(/The zebra\./g)).toHaveLength(1)
  }
  expect(v.errors).toEqual([])
})

test('a file without footnotes has no list', async () => {
  const v = await open('Text[^1] here.\n\n[^2]: Nobody marks this.\n')
  expect(await v.pagesText()).toMatch(/Text\[\^1\] here\.[^]*\[\^2\]: Nobody marks this\./)
  expect(await v.page.locator('.de-footnotes').count()).toBe(0)
})
