/** A list number and the text after it: wider than its indent, right-aligned, centred (#207) */
import { expect, test } from 'bun:test'
import { bareDocx, item, listParts, para, table } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const serve = async (blob: Promise<Blob>, params = {}) => {
  const b64 = Buffer.from(await (await blob).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1400, height: 1000 } })
}
const level = (fmt: string, text: string, ind: string, more = '', jc = 'left') => `<w:numFmt w:val="${fmt}"/>${more}<w:lvlText w:val="${text}"/><w:lvlJc w:val="${jc}"/><w:pPr>${ind}</w:pPr>`
const ind = (left: number, hanging: number) => `<w:ind w:left="${left * 20}" w:hanging="${hanging * 20}"/>`

/** each list item on the page: its number, where that starts and ends and where the text starts (pt from the paragraph's box) */
const items = (v: Viewer, root = '.de-page') =>
  v.page.evaluate((sel) =>
    [...document.querySelectorAll<HTMLElement>(`${sel} .de-marker`)].map((m) => {
      const p = m.parentElement!
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const r = document.createRange()
      const texts = document.createTreeWalker(m, NodeFilter.SHOW_TEXT)
      const num = texts.nextNode()!
      r.selectNodeContents(num)
      const b = r.getBoundingClientRect()
      r.selectNodeContents(p.querySelector('[data-o]')!)
      const t = r.getClientRects()[0]
      const pt = (x: number) => Math.round(((x - pr.left) / k) * 10) / 10
      return { num: num.textContent, from: pt(b.left), to: pt(b.right), text: pt(t.left) }
    }), root)
const near = (got: number, want: number, by = 0.8) => expect(Math.abs(got - want)).toBeLessThanOrEqual(by)

test('a number wider than its indent: the text starts at the next tab stop (#207)', async () => {
  const v = await serve(
    bareDocx(item('Definitions') + item('Three deep', 1) + item('Short', 2) + item('With a stop', 3) + item('No indent', 4) + item('A space', 5) + item('Nothing', 6), listParts(
      level('decimal', 'Article %1.', ind(36, 18)),
      level('decimal', '%1.%2.%2.%2.', ind(36, 18)),
      level('decimal', '%3.', ind(36, 18)),
      level('decimal', 'Article %4.', `<w:tabs><w:tab w:val="num" w:pos="1800"/></w:tabs>${ind(36, 18)}`),
      level('decimal', '%5.', '<w:ind w:left="200" w:firstLine="0"/>'),
      level('decimal', 'Article %6.', ind(36, 18), '<w:suff w:val="space"/>'),
      level('decimal', 'Article %7.', ind(36, 18), '<w:suff w:val="nothing"/>'),
    )),
  )
  const all = await items(v)
  // (each starts 18 pt in; the default stops are 36 pt apart)
  for (const x of [0, 1, 2, 3, 5, 6]) near(all[x].from, 18)
  near(all[0].text, 72)
  near(all[1].text, 72)
  near(all[2].text, 36)
  near(all[3].text, 90)
  near(all[4].text, 36)
  expect(all[5].text - all[5].to).toBeLessThan(5)
  expect(all[5].num!.endsWith(' ')).toBe(true)
  near(all[6].text, all[6].to)
  expect(v.errors).toEqual([])
})

test('w:lvlJc right and center: the numbers end at, or are centred on, one place, the text starts at one place (#207)', async () => {
  const list = (n: number, l: number) => Array.from({ length: n }, (_, i) => item(`Text ${i}`, l)).join('')
  const v = await serve(bareDocx(list(8, 0) + list(8, 1) + table([['']]).replace(/<w:p>.*?<\/w:p>/, item('In a cell')), listParts(level('upperRoman', '%1.', ind(36, 9), '', 'right'), level('upperRoman', '%2.', ind(36, 18), '', 'center'))))
  const all = await items(v)
  expect(all.map((x) => x.num).slice(0, 8)).toEqual(['I.', 'II.', 'III.', 'IV.', 'V.', 'VI.', 'VII.', 'VIII.'])
  for (const x of [...all.slice(0, 8), all[16]]) {
    near(x.to, 27)
    near(x.text, 36)
  }
  for (const x of all.slice(8, 16)) {
    near((x.from + x.to) / 2, 18)
    near(x.text, 36)
  }
  expect(v.errors).toEqual([])
})

test('editing: the text moves on when the number grows past its indent, and back (#207)', async () => {
  const v = await serve(bareDocx(Array.from({ length: 9 }, (_, i) => item(`Row${i}`)).join('') + para('end'), listParts(level('decimal', '%1)', ind(36, 12)))), { editable: true })
  const last = async () => (await items(v)).at(-1)!
  near((await last()).text, 36)
  await v.selectText('Row8', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('ten')
  await v.page.waitForTimeout(300)
  let x = await last()
  expect(x.num).toBe('10)')
  // ("10)" is wider than the 12 pt it has)
  near(x.text, 72)
  await v.selectText('Row0', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  x = await last()
  expect(x.num).toBe('9)')
  near(x.text, 36)
  expect(v.errors).toEqual([])
})
