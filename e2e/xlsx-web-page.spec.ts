/** "Web page" of a sheet: runs of a rich text, fills of columns and rows, and long text that ends where a filled cell begins (#654) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const LONG = 'Alpha Beta Gamma Delta Epsilon Zeta Eta Theta Iota'
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFCCFFCC"/></patternFill></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="3"><xf/><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs></styleSheet>'
const SST = [
  '<si><r><t>10</t></r><r><rPr><vertAlign val="superscript"/><sz val="11"/><rFont val="Calibri"/></rPr><t>6</t></r></si>',
  '<si><r><t xml:space="preserve">Status: </t></r><r><rPr><b/><color rgb="FFFF0000"/><sz val="11"/><rFont val="Calibri"/></rPr><t>overdue since a very long time</t></r></si>',
]

test('superscript, colors, fills and the end of a long text are those of the grid', async () => {
  const cells =
    '<row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2"><v>7</v></c></row>' +
    rows([[LONG, null, 1250, 300], [LONG], [null], ['z', null, null, 'y']]).replace(/r="([A-D]?)(\d)"/g, (_, c, r) => `r="${c}${Number(r) + 2}"`).replace('<row r="6"', '<row r="5" s="2" customFormat="1"/><row r="6"')
  const file = await book({
    styles: STYLES,
    sheets: [{ name: 'S', rows: cells, head: '<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="2" width="9" style="1"/></cols>' }],
    types: `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`,
    rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
    parts: { 'xl/sharedStrings.xml': `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">${SST.join('')}</sst>` },
  })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'page.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).not.toContain('data-de-')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const got = await page.evaluate(() => {
    const td = (r: number, c: number) => document.querySelectorAll('tr')[r].querySelectorAll('td')[c]
    const css = (el: Element) => getComputedStyle(el)
    // where the text of column A is cut off (it is whole in the file): at the edge of its cell, or past it
    const cut = (r: number) => {
      const s = css(td(r, 0))
      return s.overflow === 'hidden' ? 0 : Number(/^inset\(0px -([\d.]+)px 0px 0px\)$/.exec(s.clipPath)?.[1] ?? NaN)
    }
    return {
      super: css(td(0, 0).querySelectorAll('span')[1]).verticalAlign,
      ten: td(0, 0).textContent,
      red: css(td(1, 0).querySelectorAll('span')[1]).color,
      status: [td(1, 0).textContent, cut(1)],
      long: [td(2, 0).textContent, cut(2) - td(2, 1).getBoundingClientRect().width],
      free: [td(3, 0).textContent, cut(3)],
      fills: [css(td(0, 1)).backgroundColor, css(td(4, 0)).backgroundColor, css(td(4, 3)).backgroundColor, css(td(0, 2)).backgroundColor],
    }
  })
  await page.close()
  expect(got.super).toBe('super')
  expect(got.ten).toBe('106')
  expect(got.red).toBe('rgb(255, 0, 0)')
  expect(got.status).toEqual(['Status: overdue since a very long time', 0])
  // over the empty B3, and no further than C3 begins
  expect(got.long[0]).toBe(LONG)
  expect(Math.abs(got.long[1] as number)).toBeLessThanOrEqual(1)
  expect(got.free).toEqual([LONG, NaN])
  expect(got.fills).toEqual(['rgb(255, 230, 153)', 'rgb(204, 255, 204)', 'rgb(204, 255, 204)', 'rgba(0, 0, 0, 0)'])
  expect(v.errors).toEqual([])
})

test('a right-to-left text ends where the filled cell before it begins', async () => {
  const RTL = 'שלום עולם '.repeat(6).trim()
  const file = await book({ sheets: [{ name: 'S', rows: rows([[5, null, RTL], [null, null, RTL], ['a', 'b', 'c']]) }] })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'rtl.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).not.toContain('data-de-')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const got = await page.evaluate(() =>
    [0, 1].map((r) => {
      const tds = document.querySelectorAll('tr')[r].querySelectorAll('td')
      const cut = /^inset\(0px 0px 0px -([\d.]+)px\)$/.exec(getComputedStyle(tds[2]).clipPath)
      return [tds[2].textContent, cut && Math.round(Number(cut[1]) - tds[1].getBoundingClientRect().width)]
    }),
  )
  await page.close()
  // over the empty B1, and no further than A1 ends; with nothing before it, it runs on
  expect(got[0][0]).toBe(RTL)
  expect(Math.abs(got[0][1] as number)).toBeLessThanOrEqual(1)
  expect(got[1]).toEqual([RTL, null])
  expect(v.errors).toEqual([])
})

test('a line break of its own among the runs, and a text that only just fits, end where the number begins too', async () => {
  const run = (t: string, b = false) => `<r><rPr>${b ? '<b/>' : ''}<sz val="11"/><rFont val="Calibri"/></rPr><t xml:space="preserve">${t}</t></r>`
  const file = await book({
    styles: STYLES,
    sheets: [{
      name: 'S',
      head: '<cols><col min="1" max="1" width="16" customWidth="1"/></cols>',
      rows: rows([[null, null, 1250], ['Fits in its cell', 7], ['Short', 7], [null, 7]]).replace('<row r="1">', '<row r="1"><c r="A1" t="s"><v>0</v></c>').replace('<row r="4">', '<row r="4"><c r="A4" t="s"><v>0</v></c>'),
    }],
    types: `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`,
    rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
    parts: { 'xl/sharedStrings.xml': `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="1"><si>${run(LONG)}${run('\n', true)}${run('end')}</si></sst>` },
  })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'runs.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const got = await page.evaluate(() =>
    [...document.querySelectorAll('tr')].map((tr) => {
      const [a, b] = tr.querySelectorAll('td')
      const s = getComputedStyle(a)
      const past = Number(/^inset\(0px -([\d.]+)px 0px 0px\)$/.exec(s.clipPath)?.[1] ?? NaN)
      return [a.textContent, s.overflow === 'hidden' ? 'its cell' : Number.isNaN(past) ? 'none' : Math.abs(past - b.getBoundingClientRect().width) <= 1 ? 'one more' : past]
    }),
  )
  await page.close()
  expect(got).toEqual([[`${LONG}end`, 'one more'], ['Fits in its cell', 'its cell'], ['Short', 'none'], [`${LONG}end`, 'its cell']])
  expect(v.errors).toEqual([])
})
