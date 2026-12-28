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

test('a number with a space in it stays on one line, right-aligned and centred, in a cell too (#207)', async () => {
  const text = ['left', 'right', 'center'].map((jc, i) => level('decimal', `ARTICLE %${i + 1}`, ind(72, 18), '', jc))
  const body = [0, 1, 2].map((l) => item(`Item ${l}`, l)).join('')
  const v = await serve(bareDocx(body + table([['']]).replace(/<w:p>.*?<\/w:p>/, body), listParts(...text)))
  const heights = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-marker')].map((m) => m.parentElement!.offsetHeight))
  expect(heights.length).toBe(6)
  expect(new Set(heights).size).toBe(1)
  expect(v.errors).toEqual([])
})

test('a shaded, struck number has its shade and its line where it stands (#207)', async () => {
  const look = '<w:rPr><w:strike/><w:color w:val="FFFFFF"/><w:shd w:val="clear" w:color="auto" w:fill="000000"/></w:rPr>'
  const v = await serve(bareDocx(item('Right') + item('Centred', 1), listParts(level('decimal', 'No %1', ind(108, 36), '', 'right') + look, level('decimal', 'No %2', ind(108, 36), '', 'center') + look)))
  const behind = await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-marker')].map((m) => {
      const text = document.createTreeWalker(m, NodeFilter.SHOW_TEXT).nextNode()!
      const r = document.createRange()
      r.selectNodeContents(text)
      const n = r.getBoundingClientRect()
      const own = text.parentElement!
      const b = own.getBoundingClientRect()
      const cs = getComputedStyle(own)
      return { width: n.width > 20, covered: b.left <= n.left + 0.5 && b.right >= n.right - 0.5, fill: cs.backgroundColor, line: cs.textDecorationLine }
    }))
  for (const x of behind) expect(x).toEqual({ width: true, covered: true, fill: 'rgb(0, 0, 0)', line: 'line-through' })
  expect(behind.length).toBe(2)
})

/** the pieces of the text of each item between its tabs, pt from the paragraph's box; `point`: where the decimal point of the first is */
const pieces = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-marker')].map((m) => {
      const p = m.parentElement!
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const out: { text: string; from: number; to: number; point?: number }[] = []
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (m.contains(n) || n.textContent === '\t') continue
        r.selectNodeContents(n)
        const b = r.getBoundingClientRect()
        const at = n.textContent!.indexOf('.')
        r.setEnd(n, Math.max(0, at))
        out.push({ text: n.textContent!, from: (b.left - pr.left) / k, to: (b.right - pr.left) / k, ...(at > 0 ? { point: (r.getBoundingClientRect().right - pr.left) / k } : {}) })
      }
      return out
    }))

test('the text after a number ends at a right tab stop, is centred on a centre one, has its point at a decimal one (#207)', async () => {
  const stops = (...t: [string, number][]) => `<w:tabs>${t.map(([a, pos]) => `<w:tab w:val="${a}" w:pos="${pos * 20}"/>`).join('')}</w:tabs>`
  const first = '<w:ind w:firstLine="720"/>'
  const body = item('price\t$10') + item('middle\tnext', 1) + item('12.50\tnext', 2) + item('ends\tnext', 3) + item('hang\t$10', 4)
  const v = await serve(
    bareDocx(body + table([['']]).replace(/<w:p>.*?<\/w:p>/, item('cell\tx')), listParts(
      level('decimal', '%1.', stops(['right', 200], ['right', 400]) + first),
      level('decimal', '%2.', stops(['center', 200]) + first),
      level('decimal', '%3.', stops(['decimal', 200]) + first),
      level('decimal', '%4.', stops(['right', 200]) + first, '', 'right'),
      // (the indent is the first stop: as before)
      level('decimal', '%5.', stops(['right', 400]) + ind(36, 18)),
    )),
    { editable: true },
  )
  let all = await pieces(v)
  near(all[0][0].to, 200)
  near(all[0][1].to, 400)
  near((all[1][0].from + all[1][0].to) / 2, 200)
  // (the next default stop: which one is up to the font)
  near(all[1][1].from, (Math.floor(all[1][0].to / 36) + 1) * 36)
  near(all[2][0].point!, 200)
  near(all[3][0].to, 200)
  near(all[3][1].from, 216)
  near(all[4][0].from, 36)
  near(all[4][1].to, 400)
  near(all[5][0].to, 200)
  // typing keeps it at its stop; a text wider than the way to it starts after the number, as after any tab
  await v.selectText('price', 'end')
  await v.page.keyboard.type(' of it')
  await v.page.waitForTimeout(300)
  all = await pieces(v)
  expect(all[0][0].text).toBe('price of it')
  near(all[0][0].to, 200)
  near(all[0][1].to, 400)
  await v.page.keyboard.type(' and of all the other things that were bought')
  await v.page.waitForTimeout(300)
  all = await pieces(v)
  expect(all[0][0].from).toBeLessThan(60)
  expect(v.errors).toEqual([])
})
