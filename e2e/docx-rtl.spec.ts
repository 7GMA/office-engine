/** Right-to-left paragraphs and tables of a document on the page: order, sides, indents, list numbers, columns (#211) */
import { describe, expect, test } from 'bun:test'
import type { Table } from '../src/core/docx/types'
import { bareDocx, listParts, para, table } from '../test/docx-builder'
import { docxBlocks, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const rtl = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}<w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const cell = (t: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${rtl(t)}</w:tc>`
const RTL_TABLE = `<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('אחד')}${cell('שתיים')}</w:tr></w:tbl>`
const BODY =
  rtl('שלום עולם. (123) זהו מסמך.') +
  rtl('מוזח', '<w:ind w:start="720"/>') +
  rtl('פריט', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
  '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="1500"/></w:tabs><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>לפני</w:t><w:tab/><w:t>אחרי</w:t></w:r></w:p>' +
  RTL_TABLE +
  para('left to right') +
  table([['L1', 'L2']])
const LIST = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>')

async function open() {
  const b64 = Buffer.from(await (await bareDocx(BODY, LIST)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'rtl.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
  await v.page.locator('.de-page td').first().waitFor()
  await v.page.waitForTimeout(300)
  return v
}

/** where `text` is on the page, from the left and the right side of the text of the page (px of the page) */
const at = (v: Viewer, text: string) =>
  v.page.evaluate((needle) => {
    // (the paragraph above the tables has all of the width: the left and the right of the text)
    const all = document.querySelectorAll<HTMLElement>('.de-page .de-p')
    const frame = all[0].getBoundingClientRect()
    const k = frame.width / all[0].offsetWidth
    for (const p of all) {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      for (let t = walker.nextNode(); t; t = walker.nextNode()) {
        const i = (t.textContent ?? '').indexOf(needle)
        if (i < 0) continue
        const r = document.createRange()
        r.setStart(t, i)
        r.setEnd(t, i + needle.length)
        const box = r.getBoundingClientRect()
        return { left: (box.left - frame.left) / k, right: (frame.right - box.right) / k }
      }
    }
    throw new Error(`no ${needle}`)
  }, text)

const columns = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).filter((b): b is Table => b.t === 'tbl').map((t) => ({ bidi: !!t.bidi, cells: t.rows[0].cells.map((c) => c.blocks.map((b) => (b.t === 'p' ? paraText(b) : '')).join('')) }))

describe('right to left on the page', () => {
  test('a paragraph is read from the right, its indent and its number are there', async () => {
    const v = await open()
    // the first word at the right edge, what follows it leftwards
    const [hello, number, last] = [await at(v, 'שלום'), await at(v, '123'), await at(v, 'מסמך')]
    expect(hello.right).toBeLessThan(1)
    expect(number.left).toBeLessThan(hello.left)
    expect(last.left).toBeLessThan(number.left)
    // 720 twips: 48 px
    expect((await at(v, 'מוזח')).right).toBeCloseTo(48, 0)
    const [mark, item] = [await at(v, '1.'), await at(v, 'פריט')]
    expect(mark.right).toBeLessThan(item.right)
    expect(item.right).toBeCloseTo(48, 0)
    // a tab stop 100 px from the right
    expect((await at(v, 'לפני')).right).toBeLessThan(1)
    expect((await at(v, 'אחרי')).right).toBeCloseTo(100, 0)
    // a left-to-right paragraph is as it was
    expect((await at(v, 'left to right')).left).toBeLessThan(1)
    await v.page.getByText('מוזח').click()
    await v.page.waitForTimeout(200)
    expect(await v.page.getByRole('button', { name: 'Align right' }).first().getAttribute('aria-pressed')).toBe('true')
    expect(v.errors).toEqual([])
  })

  test('a table has its columns from the right; its column commands and edges are those seen', async () => {
    const v = await open()
    const [one, two] = [await at(v, 'אחד'), await at(v, 'שתיים')]
    expect(one.right).toBeLessThan(12)
    expect(two.left).toBeLessThan(one.left)
    expect((await at(v, 'L1')).left).toBeLessThan((await at(v, 'L2')).left)

    // the edge of the first column is at its left: dragged further left, the column is wider
    const width = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page table')[0].querySelectorAll('td')].map((td) => td.offsetWidth))
    const was = await width()
    const handle = (await v.page.locator('.de-page .de-col-resize').first().boundingBox())!
    const cellBox = (await v.page.locator('.de-page td').first().boundingBox())!
    expect(Math.abs(handle.x + handle.width / 2 - cellBox.x)).toBeLessThan(3)
    await v.page.mouse.move(handle.x + 3, handle.y + 3)
    await v.page.mouse.down()
    await v.page.mouse.move(handle.x - 37, handle.y + 3, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(400)
    const now = await width()
    expect(now[0]).toBeGreaterThan(was[0] + 20)
    expect(now[1]).toBeLessThan(was[1] - 20)

    await v.page.getByText('אחד').click({ button: 'right' })
    await v.page.getByText('Insert column left').click()
    await v.page.waitForTimeout(400)
    expect((await columns(v))[0]).toEqual({ bidi: true, cells: ['אחד', '', 'שתיים'] })
    // (and on the page the new one is at the left of the one it was asked for)
    const cells = await v.page.evaluate(() => [...document.querySelectorAll('.de-page table')[0].querySelectorAll('td')].map((td) => td.getBoundingClientRect().left))
    expect(cells[1]).toBeLessThan(cells[0])
    expect(v.errors).toEqual([])
  })

  test('a column asked for beside a merged cell stands beside all of it', async () => {
    const wide = (t: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>${para(t)}</w:tc>`
    const one = (t: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`
    const merged = (tblPr: string, name: string) =>
      `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${wide(`${name}wide`)}${one(`${name}one`)}</w:tr><w:tr>${one(`${name}a`)}${one(`${name}b`)}${one(`${name}c`)}</w:tr></w:tbl>`
    const b64 = Buffer.from(await (await bareDocx(merged('<w:bidiVisual/>', 'r') + para('between') + merged('', 'l'))).arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'merged.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
    await v.page.locator('.de-page td').first().waitFor()
    for (const [cell, command] of [['rwide', 'Insert column left'], ['lwide', 'Insert column right']]) {
      await v.page.getByText(cell, { exact: true }).click({ button: 'right' })
      await v.page.getByText(command).click()
      await v.page.waitForTimeout(400)
    }
    const after = ['wide', '', 'one']
    const rows = (await docxBlocks((await v.save()).bytes)).filter((b): b is Table => b.t === 'tbl').map((t) => t.rows.map((r) => r.cells.map((c) => `${c.blocks.map((b) => (b.t === 'p' ? paraText(b) : '')).join('')}${c.colSpan > 1 ? `×${c.colSpan}` : ''}`)))
    expect(rows).toEqual(['r', 'l'].map((name) => [after.map((t, i) => (i ? (t ? name + t : '') : `${name}${t}×2`)), [`${name}a`, `${name}b`, '', `${name}c`]]))
    expect(v.errors).toEqual([])
  })
})
