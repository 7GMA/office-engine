/** The caret and both ends of a selection stay in the text of a document: keys at its edges, presses and drags beside it */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para, table, type DocxParts } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const four = para('First paragraph here.') + para('Short two.') + para('Third one, a bit longer than two.') + para('Fourth.')
const SMALL = '<w:pgSz w:w="8000" w:h="4000"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000" w:header="400" w:footer="400"/>'
const pages = para('One') + para('Page one last') + para('Page two first', '<w:pageBreakBefore/>') + para('Page two last')

const open = async (body: string, parts: DocxParts = {}, params = {}, mac = false) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params },
    { viewport: { width: 1400, height: 900 }, setup: async (v) => void (mac && (await v.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' })))) },
  )
}
/** the selection on screen: the paragraph and the letters before each end, `out` for an end in no paragraph */
const shown = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const at = (n: Node | null, o: number) => {
      const p = n && (n instanceof Element ? n : n.parentElement)?.closest<HTMLElement>('.de-pages [data-pa]')
      if (!p) return 'out'
      const r = document.createRange()
      r.setStart(p, 0)
      r.setEnd(n!, o)
      return `${p.dataset.pa}:${r.toString().replace(/\u200b/g, '').length}`
    }
    const [a, f] = [at(s.anchorNode, s.anchorOffset), at(s.focusNode, s.focusOffset)]
    return a === f ? a : `${a} ${f}`
  })
const shows = async (v: Viewer, want: string) => {
  for (const until = Date.now() + 15_000; Date.now() < until && (await shown(v)) !== want; ) await v.page.waitForTimeout(30)
  expect(await shown(v)).toBe(want)
}
const texts = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map(paraText)
const press = async (v: Viewer, keys: string, want: string) => {
  await v.page.keyboard.press(keys)
  await shows(v, want)
}
/** a point beside (`L`, `R`: in the margins) or after `n` letters of the paragraph with this text, moved down by `dy` */
const point = (v: Viewer, text: string, x: 'L' | 'R' | number, dy = 0) =>
  v.page.evaluate(
    ([text, x, dy]) => {
      const el = [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-pa]')].find((e) => e.textContent!.includes(text))!
      const n = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!
      const r = document.createRange()
      r.setStart(n, typeof x === 'number' ? x : 0)
      r.setEnd(n, typeof x === 'number' ? x : 1)
      const b = r.getClientRects()[0]
      const page = el.closest('.de-page')!.getBoundingClientRect()
      return [x === 'L' ? page.left + 30 : x === 'R' ? page.right - 30 : b.left, (b.top + b.bottom) / 2 + dy] as [number, number]
    },
    [text, x, dy] as const,
  )
const click = async (v: Viewer, at: Parameters<typeof point> extends [any, ...infer A] ? A : never, want: string) => {
  await v.page.mouse.click(...(await point(v, ...at)))
  await shows(v, want)
}

describe('keys (#187)', () => {
  test('↑ on the first line goes to its start, again and again, and typing goes on', async () => {
    const v = await open(four)
    await v.selectText('Short two.', 'end')
    await v.page.keyboard.press('ArrowUp')
    await press(v, 'ArrowUp', '0:0')
    await press(v, 'ArrowUp', '0:0')
    // (none waited for: each is pressed before the browser has told of the one before)
    for (let i = 0; i < 5; i++) await v.page.keyboard.press('ArrowUp')
    await v.page.keyboard.type('A')
    await press(v, 'ArrowLeft', '0:0')
    await press(v, 'ArrowLeft', '0:0')
    await press(v, 'PageUp', '0:0')
    await v.page.keyboard.type('B')
    expect((await texts(v))[0]).toBe('BAFirst paragraph here.')
    // Shift: the selection grows as far
    await v.selectText('Short two.', 'end')
    for (let i = 0; i < 4; i++) await v.page.keyboard.press('Shift+ArrowUp')
    await shows(v, '1:10 0:0')
    await v.page.keyboard.type('C')
    expect(await texts(v)).toEqual(['C', 'Third one, a bit longer than two.', 'Fourth.'])
    expect(v.errors).toEqual([])
  })

  test('Ctrl+Home and Ctrl+End go to the start and the end of a long document', async () => {
    const v = await open(Array.from({ length: 200 }, (_, i) => para(`Line ${i + 1} of the text`)).join(''))
    const inView = () => v.page.waitForFunction(() => {
      const s = getSelection()!
      const r = document.createRange()
      r.setStart(s.focusNode!, s.focusOffset)
      const [b, box] = [r.getBoundingClientRect(), document.querySelector('.de-scroll')!.getBoundingClientRect()]
      return b.height > 0 && b.top >= box.top && b.bottom <= box.bottom
    })
    await v.selectText('Line 20 of', 'end')
    await press(v, 'ControlOrMeta+End', '199:20')
    await inView()
    await press(v, 'ControlOrMeta+Home', '0:0')
    await inView()
    await v.page.keyboard.type('Top. ')
    await press(v, 'ControlOrMeta+Shift+End', '0:5 199:20')
    await inView()
    await v.page.keyboard.press('Backspace')
    expect(await texts(v)).toEqual(['Top. '])
    expect(v.errors).toEqual([])
  })

  test('⌘↑ and ⌘↓ on a Mac do so too', async () => {
    const v = await open(four, {}, {}, true)
    await v.selectText('Third', 'end')
    await press(v, 'Meta+ArrowUp', '0:0')
    await press(v, 'Meta+ArrowDown', '3:7')
    await press(v, 'Meta+Shift+ArrowUp', '3:7 0:0')
    expect(v.errors).toEqual([])
  })

  test('from page to page, and out of a table', async () => {
    const v = await open(pages + table([['aa', 'bb']]), { sectPr: SMALL })
    await v.selectText('Page two first', 'start')
    await press(v, 'ArrowLeft', '1:13')
    await press(v, 'ArrowRight', '2:0')
    await v.selectText('bb', 'end')
    await press(v, 'ArrowDown', '4.0.1.0:2')
    await press(v, 'ArrowDown', '4.0.1.0:2')
    await v.selectText('aa', 'start')
    await press(v, 'ArrowLeft', '3:13')
    // the next page is not drawn while it is far below the view
    const w = await open(pages)
    await w.selectText('Page one last', 'end')
    await press(w, 'ArrowDown', '2:0')
    await press(w, 'ArrowUp', '1:0')
    expect([...v.errors, ...w.errors]).toEqual([])
  })
})

describe('the pointer (#186)', () => {
  test('a drag into the margin selects to the end of the line, and what is highlighted is what is deleted', async () => {
    const v = await open(four)
    await v.page.mouse.move(...(await point(v, 'Short', 5)))
    await v.page.mouse.down()
    await v.page.mouse.move(...(await point(v, 'Third', 10)), { steps: 3 })
    await v.page.mouse.move(...(await point(v, 'Third', 'R')), { steps: 3 })
    await shows(v, '1:5 2:33')
    // into the left margin and the header, back, and let go
    await v.page.mouse.move(...(await point(v, 'Short', 'L')), { steps: 3 })
    await shows(v, '1:5 1:0')
    await v.page.mouse.move(...(await point(v, 'First', 5, -80)), { steps: 3 })
    await shows(v, '1:5 0:5')
    await v.page.mouse.move(...(await point(v, 'Third', 'R')), { steps: 3 })
    await v.page.mouse.up()
    await shows(v, '1:5 2:33')
    await v.page.keyboard.press('Backspace')
    expect(await texts(v)).toEqual(['First paragraph here.', 'Short', 'Fourth.'])
    // one that begins in the margin, and Shift
    await v.page.mouse.move(...(await point(v, 'Short', 'L')))
    await v.page.mouse.down()
    await v.page.mouse.move(...(await point(v, 'Fourth', 3)), { steps: 4 })
    await v.page.mouse.up()
    await shows(v, '1:0 2:3')
    await click(v, ['First', 5], '0:5')
    await v.page.keyboard.down('Shift')
    await click(v, ['Short', 'R'], '0:5 1:5')
    await v.page.keyboard.up('Shift')
    await v.page.keyboard.type('X')
    expect(await texts(v)).toEqual(['FirstX', 'Fourth.'])
    expect(v.errors).toEqual([])
  })

  test('a click in a margin, in the header and between two pages puts the caret in the line beside it', async () => {
    const v = await open(pages, { sectPr: SMALL })
    await click(v, ['Page two last', 13], '3:13')
    await click(v, ['Page one last', 'L'], '1:0')
    await click(v, ['Page one last', 'R'], '1:13')
    await click(v, ['One', 'R', -40], '0:3')
    await click(v, ['Page two first', 'L', -50], '2:0')
    await v.page.keyboard.type('X')
    expect(await texts(v)).toEqual(['One', 'Page one last', 'XPage two first', 'Page two last'])
    expect(v.errors).toEqual([])
  })

  test('in columns, beside a table, in right-to-left text, and at the end of a line that goes on', async () => {
    const v = await open(para('left one') + para('left two') + para('left three') + table([['aa', 'bb'], ['cc', 'dd']], { widths: [900, 900] }) + para('שלום עולם', '<w:bidi/>') + para('一二三四五六七八九十'.repeat(12)))
    await click(v, ['bb', 'R'], '3.0.1.0:2')
    await click(v, ['cc', 'L'], '3.1.0.0:0')
    await click(v, ['שלום', 'R'], '4:0')
    await click(v, ['שלום', 'L'], '4:9')
    // the caret is shown at the end of the line clicked beside, not at the start of the next one
    await v.page.mouse.click(...(await point(v, '一', 'R')))
    const line = async () => {
      const n = Number((await shown(v)).split(':')[1])
      await v.page.keyboard.press('Shift+Home')
      return [n, await shown(v)] as const
    }
    const [n, sel] = await line()
    expect(n).toBeGreaterThan(20)
    expect(sel).toBe(`5:${n} 5:0`)
    const c = await open(Array.from({ length: 14 }, (_, i) => para(`c${i + 1}.`)).join(''), { sectPr: `${SMALL}<w:cols w:num="2" w:space="720"/>` })
    await click(c, ['c3.', 'L'], '2:0')
    await click(c, ['c14.', 0, 40], '13:0')
    expect([...v.errors, ...c.errors]).toEqual([])
  })

  test('three clicks select the paragraph as before, and text that is only shown can be selected', async () => {
    const field = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
    const toc = `<w:p>${field('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${field('separate')}<w:r><w:t>Contents one</w:t></w:r></w:p><w:p><w:r><w:t>Contents two</w:t></w:r>${field('end')}</w:p>`
    const v = await open(four + toc + para('Last.'))
    await v.page.mouse.click(...(await point(v, 'Short', 3)), { clickCount: 3 })
    await v.page.keyboard.type('Y')
    const b = (await v.page.getByText('Contents one').first().boundingBox())!
    await v.page.mouse.move(b.x + 2, b.y + b.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(b.x + b.width - 2, b.y + b.height / 2, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForFunction(() => /^Contents/.test(getSelection()!.toString()))
    expect((await texts(v)).slice(0, 3)).toEqual(['First paragraph here.', 'Y', 'Third one, a bit longer than two.'])
    expect(v.errors).toEqual([])
  })
})
