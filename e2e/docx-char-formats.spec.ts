/** Rarer character formats: colored underlines, boxes, raised text, letter width, emphasis marks, effects and ruby (#326) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (runs: string) => `<w:p>${runs}</w:p>`
const BOX = '<w:bdr w:val="single" w:sz="8" w:space="0" w:color="00FF00"/>'
const RUBY = '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/><w:hpsRaise w:val="20"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>kana guide</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>'

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', zoom: 1, ...params })
}
const documentXml = async (v: Viewer) => new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')

/** the box of a text of the page (its first text node that holds it), px */
const box = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const w = document.createTreeWalker(document.querySelector('.de-page')!, NodeFilter.SHOW_TEXT)
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const i = n.nodeValue!.indexOf(text)
      if (i < 0) continue
      const r = document.createRange()
      r.setStart(n, i)
      r.setEnd(n, i + text.length)
      const b = r.getBoundingClientRect()
      return { x: b.left, r: b.right, y: b.top, b: b.bottom, w: b.width }
    }
  }, text).then((b) => b!)
const css = (v: Viewer, text: string, ...names: string[]) =>
  v.page.evaluate(([text, ...names]) => {
    const el = [...document.querySelectorAll('.de-page [data-o]')].find((e) => e.textContent === text)!
    return names.map((n) => getComputedStyle(el).getPropertyValue(n))
  }, [text, ...names])

test('underline color, box, raised text, marks and effects are drawn, and the text stands where it did (#326)', async () => {
  const words = (on: boolean) => p([['under', '<w:u w:val="single" w:color="FF0000"/>'], ['boxed', BOX], ['same', `${BOX}<w:i/>`], ['plain', ''], ['marks', '<w:em w:val="dot"/>'], ['shade', '<w:shadow/>']].map(([t, f]) => run(t, on ? f : f.includes('<w:i/>') ? '<w:i/>' : '')).join('') + run('up', on ? '<w:position w:val="12"/>' : ''))
  const v = await serve(words(true) + words(false))
  expect(await css(v, 'under', 'text-decoration-line', 'text-decoration-color')).toEqual(['underline', 'rgb(255, 0, 0)'])
  expect(await css(v, 'marks', 'text-emphasis-style')).toEqual(['dot'])
  expect((await css(v, 'shade', 'text-shadow'))[0]).not.toBe('none')
  // one box around the two runs that have it
  expect(await css(v, 'boxed', 'border-left-style', 'border-right-style', 'border-top-style')).toEqual(['solid', 'none', 'solid'])
  expect(await css(v, 'same', 'border-left-style', 'border-right-style', 'border-top-style')).toEqual(['none', 'solid', 'solid'])
  // nothing of it moves the text beside it; raised text is 6 pt higher
  // (word by word: runs of one look are one span, so the plain paragraph has fewer of them)
  const at = await v.page.evaluate((words) => [...document.querySelectorAll('.de-page .de-p')].slice(0, 2).map((el) => words.map((word) => {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const i = n.nodeValue!.indexOf(word)
      if (i < 0) continue
      const r = document.createRange()
      r.setStart(n, i)
      r.setEnd(n, i + word.length)
      const b = r.getBoundingClientRect()
      return [b.left, b.bottom]
    }
    return [NaN, NaN]
  })), ['under', 'boxed', 'same', 'plain', 'marks', 'shade', 'up'])
  at[0].forEach(([x], i) => expect(Math.abs(x - at[1][i][0])).toBeLessThan(2))
  const zoom = await v.page.evaluate(() => document.querySelector('.de-page')!.getBoundingClientRect().width / 816)
  expect((at[0][3][1] - at[0][6][1]) / zoom).toBeCloseTo(8, 0)
  expect(v.errors).toEqual([])
})

test('wider and narrower letters take their room, wrap at words, and are typed in and undone (#326)', async () => {
  const v = await serve(p(run('measure ', '<w:w w:val="200"/>') + run('next')) + p(run('measure next')) + p(run('alpha beta gamma delta '.repeat(6), '<w:w w:val="150"/>')), { editable: true, onSave: true })
  const width = async () => (await box(v, 'measure')).w
  const plain = await v.page.evaluate(() => { const n = document.querySelectorAll('.de-page .de-p')[1].querySelector('[data-o]')!.firstChild!; const r = document.createRange(); r.setStart(n, 0); r.setEnd(n, 7); return r.getBoundingClientRect().width })
  expect((await width()) / plain).toBeCloseTo(2, 1)
  // (as high as other text, on the same line)
  const [wide, next] = [await box(v, 'measure'), await box(v, 'next')]
  expect(Math.abs(wide.b - next.b)).toBeLessThan(1.5)
  expect(Math.abs(wide.b - wide.y - (next.b - next.y))).toBeLessThan(1.5)
  // the long paragraph is of several lines, none past the margin
  const tops = await v.page.evaluate(() => { const el = document.querySelectorAll('.de-page .de-p')[2]; const right = el.getBoundingClientRect().right; const rs = [...el.querySelectorAll('.de-wide')].map((e) => e.getBoundingClientRect()); return [new Set(rs.map((r) => Math.round(r.bottom))).size, rs.every((r) => r.right <= right + 1)] })
  expect(tops[0]).toBeGreaterThan(1)
  expect(tops[1]).toBe(true)
  const before = await width()
  await v.selectText('measure', 'end')
  await v.page.keyboard.type('ment of')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page .de-p').first().innerText()).toBe('measurement of next')
  expect(await v.page.locator('.de-page .de-wide').first().innerText()).toBe('measurement')
  expect(await documentXml(v)).toContain('<w:w w:val="200"/>')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page .de-p').first().innerText()).toBe('measure next')
  expect(await width()).toBeCloseTo(before, 0)
  expect(v.errors).toEqual([])
})

test('ruby: the guide text is over its base, the two are one object, and the file keeps them (#326)', async () => {
  const v = await serve(p(run('one ') + RUBY + run(' two')) + para('next'), { editable: true, onSave: true })
  const [base, guide] = [await box(v, 'BASE'), await box(v, 'kana guide')]
  expect(guide.b).toBeLessThanOrEqual(base.y + 2)
  expect(Math.abs((guide.x + guide.r) / 2 - (base.x + base.r) / 2)).toBeLessThan(1.5)
  await v.selectText('one ', 'end')
  // (one step over it)
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('X')
  await v.page.waitForTimeout(200)
  const xml = await documentXml(v)
  expect(xml).toContain('<w:t>kana guide</w:t>')
  expect(xml.indexOf('X')).toBeGreaterThan(xml.indexOf('</w:ruby>'))
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page ruby').count()).toBe(0)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page rt').innerText()).toBe('kana guide')
  expect(v.errors).toEqual([])
})

test('a line of an exact height keeps it, whatever is over or beside the letters in it (#326)', async () => {
  const looks = ['', '<w:position w:val="24"/>', '<w:w w:val="150"/>', BOX, '<w:em w:val="dot"/>', '<w:em w:val="dot"/><w:w w:val="150"/>']
  const exact = (runs: string) => `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr>${run('text ')}${runs}</w:p>`
  const v = await serve([...looks.map((x) => exact(run('word', x))), exact(RUBY)].join(''))
  const lines = await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((e) => Math.round(e.getBoundingClientRect().height)))
  expect(lines).toEqual(lines.map(() => lines[0]))
  // the guide text is over its base there too, and the letters with marks are on the line of the text before them
  const [base, guide] = [await box(v, 'BASE'), await box(v, 'kana guide')]
  expect(guide.b).toBeLessThanOrEqual(base.y + 6)
  const feet = await v.page.evaluate(() => [4, 5].map((i) => {
    const [a, b] = [...document.querySelectorAll('.de-page .de-p')[i].querySelectorAll('[data-o]')].map((e) => { const r = document.createRange(); let n: Node = e; while (n.firstChild) n = n.firstChild; r.selectNode(n); return r.getBoundingClientRect().bottom })
    return Math.abs(a - b)
  }))
  for (const d of feet) expect(d).toBeLessThan(1.5)
  expect(v.errors).toEqual([])
})

test('in a right-to-left paragraph a box over two runs is open between them, and tabs in one leave one box (#326)', async () => {
  const v = await serve(`<w:p><w:pPr><w:bidi/></w:pPr>${run('שלום', `${BOX}<w:rtl/>`)}${run('עולם', `${BOX}<w:rtl/><w:b/>`)}</w:p>` + `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="4000"/></w:tabs></w:pPr>${run('left\tright', BOX).replace('\t', '</w:t><w:tab/><w:t>')}</w:p>`)
  const edges = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => [...p.querySelectorAll<HTMLElement>('[data-o]')].filter((e) => e.textContent).map((e) => { const s = getComputedStyle(e); return `${s.borderLeftStyle !== 'none' ? 'l' : ''}${s.borderRightStyle !== 'none' ? 'r' : ''}` })))
  // the first run stands at the right
  expect(edges[0]).toEqual(['r', 'l'])
  expect([edges[1][0], edges[1][edges[1].length - 1]]).toEqual(['l', 'r'])
  expect(edges[1].join('')).toBe('lr')
  expect(v.errors).toEqual([])
})
