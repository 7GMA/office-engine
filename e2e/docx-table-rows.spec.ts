/** Exact rows, turned text, hidden rows, lines across and cells apart in the document view (#325) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const cell = (text: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${para(text)}</w:tc>`
const row = (cells: string, pr = '') => `<w:tr><w:trPr>${pr}</w:trPr>${cells}</w:tr>`
const tbl = (rows: string, pr = '') => `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/>${pr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`
const src = async (body: string) => `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')}`
const LONG = 'many words '.repeat(40)
const line = (s: string) => `<w:${s} w:val="single" w:sz="8" w:color="FF0000"/>`

const BODY =
  tbl(
    row(cell(LONG) + cell('cut'), '<w:trHeight w:val="600" w:hRule="exact"/>') +
      row(cell('Going up', '<w:textDirection w:val="btLr"/>') + cell('Going down', '<w:textDirection w:val="tbRl"/>')) +
      row(cell('secret') + cell('row'), '<w:hidden/>') +
      row(cell('last', `<w:tcBorders>${line('tl2br')}</w:tcBorders>`) + cell('cell')),
  ) + para('after')

test('rows are as high as the file says, turned text stands, a hidden row is not there (#325)', async () => {
  const v = await viewer({ src: await src(BODY), name: 'case.docx', editable: true })
  await v.page.locator('.de-page .de-turn-rl').waitFor()
  const rows = await v.page.evaluate(() => [...document.querySelectorAll('.de-page tr')].map((r) => (r.getBoundingClientRect().height * 266.67) / r.closest('table')!.getBoundingClientRect().width))
  expect(Math.abs(rows[0] - 40)).toBeLessThan(2)
  expect(rows[1]).toBeGreaterThan(30)
  expect(rows[2]).toBe(0)
  const turned = await v.page.evaluate(() => ['up', 'down'].map((w) => {
    const r = [...document.querySelectorAll('.de-page .de-turn')].find((e) => e.textContent!.includes(w))!.firstElementChild!.getBoundingClientRect()
    return r.height > r.width
  }))
  expect(turned).toEqual([true, true])
  expect(await v.page.locator('.de-page td').filter({ hasText: 'last' }).evaluate((e) => getComputedStyle(e).backgroundImage)).toContain('linear-gradient')
  // (Tab from the cell before the hidden row, then what is typed)
  await v.selectText('Going down', 'end')
  await v.page.keyboard.type(' far')
  await v.page.waitForFunction(() => document.querySelector('.de-page .de-turn-rl')?.textContent?.includes('Going down far'))
  await v.page.keyboard.press('Tab')
  await v.page.keyboard.type('typed')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-page tr')].pop()?.textContent?.startsWith('typed'))
  // (Find does not go to what is not shown)
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.locator('.de-find input').first().fill('secret')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '0 / 0')
  expect(v.errors).toEqual([])
})

test('cells that stand apart have room between them, and the table its lines (#325)', async () => {
  const lines = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('')}</w:tblBorders>`
  const v = await viewer({ src: await src(tbl(row(cell('a') + cell('b')) + row(cell('c') + cell('d')), `<w:tblCellSpacing w:w="75" w:type="dxa"/>${lines}`) + para('after')), name: 'case.docx' })
  await v.page.locator('.de-page .de-tbl').waitFor()
  const g = await v.page.evaluate(() => {
    const t = document.querySelector('.de-page .de-tbl') as HTMLElement
    // (the page is as wide as the window lets it: measured in the width of the table's two columns)
    const zoom = t.getBoundingClientRect().width / 266.67
    const [a, b, c] = [...t.querySelectorAll('td')].map((e) => e.getBoundingClientRect())
    return { across: (b.left - a.right) / zoom, down: (c.top - a.bottom) / zoom, line: getComputedStyle(t).borderTopColor }
  })
  expect(Math.abs(g.across - 10)).toBeLessThan(1)
  expect(Math.abs(g.down - 10)).toBeLessThan(1)
  expect(g.line).toBe('rgb(255, 0, 0)')
})

test('in a right-to-left table too, its lines and columns the other way round (#325)', async () => {
  const lines = `<w:tblBorders>${line('left')}<w:right w:val="single" w:sz="8" w:color="0000FF"/></w:tblBorders>`
  const v = await viewer({ src: await src(tbl(row(cell('a', '<w:textDirection w:val="btLr"/>') + cell('b')) + row(cell('h') + cell('i'), '<w:hidden/>') + row(cell('c') + cell('d')), `<w:bidiVisual/><w:tblCellSpacing w:w="75" w:type="dxa"/>${lines}`) + para('after')), name: 'case.docx' })
  await v.page.locator('.de-page .de-tbl').waitFor()
  const g = await v.page.evaluate(() => {
    const t = document.querySelector('.de-page .de-tbl') as HTMLElement
    const box = t.getBoundingClientRect()
    const zoom = box.width / 266.67
    const [a, b, h] = [...t.querySelectorAll('td')].map((e) => e.getBoundingClientRect())
    const s = getComputedStyle(t)
    return { across: (a.left - b.right) / zoom, edge: (box.right - a.right) / zoom, hidden: h.height, right: s.borderRightColor, left: s.borderLeftColor }
  })
  expect(Math.abs(g.across - 10)).toBeLessThan(1)
  expect(Math.abs(g.edge - 10)).toBeLessThan(3)
  expect([g.hidden, g.right, g.left]).toEqual([0, 'rgb(255, 0, 0)', 'rgb(0, 0, 255)'])
})
