/** Text at a right, centre or decimal tab stop past the edge of its paragraph stays on its line (#768) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table, type DocxParts } from '../test/docx-builder'
import { docxParas, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (body: string, parts: DocxParts = {}, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1400, height: 1000 } })
}
const stops = (...t: [string, number][]) => `<w:tabs>${t.map(([a, pos]) => `<w:tab w:val="${a}" w:pos="${pos * 20}" w:leader="dot"/>`).join('')}</w:tabs>`
const tabbed = (pPr: string, ...parts: string[]) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${parts.map((t, i) => `${i ? '<w:tab/>' : ''}<w:t xml:space="preserve">${t}</w:t>`).join('')}</w:r></w:p>`
const indR = (pt: number) => `<w:ind w:right="${pt * 20}"/>`

/** each paragraph (`sel`): how many lines it has, and where each piece between its tabs ends (pt from its left edge) */
const read = (v: Viewer, sel = '.de-page .de-p') =>
  v.page.evaluate((sel) =>
    [...document.querySelectorAll<HTMLElement>(sel)].map((p) => {
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      const tops = new Set<number>()
      const ends: number[] = []
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (n.textContent === '\t' || !n.textContent!.trim()) continue
        r.selectNodeContents(n)
        const rects = [...r.getClientRects()].filter((x) => x.width)
        for (const x of rects) tops.add(Math.round(x.top))
        ends.push(Math.round((rects[rects.length - 1].right - pr.left) / k))
      }
      return { lines: tops.size, high: Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight)), ends }
    }), sel)

test('the page number stays on its line and ends at the stop, past the indent and in the margin (#768)', async () => {
  const right = (pos: number, pt = 0, ...parts: string[]) => tabbed(stops(['right', pos]) + indR(pt), ...(parts.length ? parts : ['Chapter 1', '15']))
  const long = 'Words of a title that is longer than one line '.repeat(3).trim()
  const v = await open([right(468), right(468, 36), right(470), right(500), right(468, 36, 'Chapter', 'page 15'), right(468, 72, long, '15')].join(''))
  const got = await read(v)
  expect(got.slice(0, 5).map((x) => [x.lines, x.high, x.ends.at(-1)])).toEqual([[1, 1, 468], [1, 1, 468], [1, 1, 470], [1, 1, 500], [1, 1, 468]])
  // (the title of several lines still ends at the indent; the number stands beside its last line)
  expect(got[5].lines).toBe(got[5].high)
  expect(got[5].ends.at(-1)).toBe(468)
  const widest = await v.page.evaluate(() => {
    const p = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].at(-1)!
    const r = document.createRange()
    r.selectNodeContents(p.querySelector('[data-o]')!.firstChild!)
    const pr = p.getBoundingClientRect()
    return Math.max(...[...r.getClientRects()].map((x) => ((x.right - pr.left) / pr.width) * 468))
  })
  expect(widest).toBeLessThanOrEqual(396.5)
  expect(v.errors).toEqual([])
})

test('centre and decimal stops, several stops, a line break after them; in runs of their own (#768)', async () => {
  const two = `<w:p><w:pPr>${stops(['right', 440], ['right', 490])}${indR(36)}</w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>one</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t><w:tab/><w:t>two</w:t></w:r></w:p>`
  const v = await open(
    tabbed(stops(['center', 440]) + indR(36), 'a', 'wwwwww') +
      tabbed(stops(['decimal', 440]) + indR(36), 'a', '1.25') +
      two +
      tabbed(stops(['right', 468]) + indR(36), 'a', '15').replace('</w:r></w:p>', '<w:br/><w:t>next line</w:t></w:r></w:p>') +
      para('end'),
  )
  const got = await read(v)
  expect(got.map((x) => x.lines)).toEqual([1, 1, 1, 2, 1])
  expect(got[0].ends[1]).toBeGreaterThan(445)
  expect(got[1].ends[1]).toBeGreaterThan(445)
  expect(got[2].ends.slice(-3)).toEqual([expect.any(Number), 440, 490])
  expect(got[3].ends[1]).toBe(468)
  expect(got[3].ends[2]).toBeLessThan(100)
  expect(v.errors).toEqual([])
})

test('as before in a table cell, beside a text column, off the page, and where the text has no room (#768)', async () => {
  const at = (pos: number, pt = 0) => tabbed(stops(['right', pos]) + indR(pt), 'a', '15')
  const cell = (p: string) => table([['x']], { widths: [4000] }).replace(para('x'), p)
  const cols = { sectPr: '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/>' }
  let v = await open(cell(at(230)) + at(600) + cell(at(180, 36)))
  expect((await read(v)).map((x) => x.lines)).toEqual([2, 2, 1])
  v = await open(at(230) + at(200, 36), cols)
  expect((await read(v)).map((x) => x.lines)).toEqual([2, 1])
  expect(v.errors).toEqual([])
})

test('editing: typing before and after the tab, the indent taken away, undo; the file keeps its text (#768)', async () => {
  const v = await open(tabbed(stops(['right', 468]) + indR(36), 'Chapter', '15') + para('after'), {}, { editable: true })
  await v.selectText('Chapter', 'end')
  await v.page.keyboard.type(' one')
  await v.selectText('15', 'end')
  await v.page.keyboard.type('6')
  await v.page.waitForTimeout(300)
  let [first] = await read(v)
  expect([first.lines, first.ends.at(-1)]).toEqual([1, 468])
  expect(await v.page.evaluate(() => document.querySelector('.de-page .de-p')!.textContent)).toBe('Chapter one\t156')
  // the caret stands behind the number, where it is seen
  const caret = await v.page.evaluate(() => {
    const s = getSelection()!
    return { text: s.anchorNode!.textContent, at: s.anchorOffset }
  })
  expect(caret).toEqual({ text: '156', at: 3 })
  // the tab taken out: nothing stays moved
  await v.selectText('156', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  ;[first] = await read(v)
  expect(first.ends.at(-1)).toBeLessThan(120)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  ;[first] = await read(v)
  expect([first.lines, first.ends.at(-1)]).toEqual([1, 468])
  const blocks = await docxParas((await v.save()).bytes)
  expect(blocks.map((p) => p.runs.map((x) => ('text' in x ? x.text : '')).join(''))).toEqual(['Chapter one\t156', 'after'])
  expect(v.errors).toEqual([])
})
