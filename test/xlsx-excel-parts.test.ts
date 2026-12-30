/** Parts of a saved workbook that agree with each other and with what Excel takes (#1204 #1208–#1212 #1243 #1247 #1283) */
import { describe, expect, test } from 'bun:test'
import { BUILTIN_FORMATS, formatValue, quotedFormat } from '../src/core/xlsx/numfmt'
import { FIELD_FORMATS } from '../src/core/convert'
import { badFormat, problems } from './xlsx-valid'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const SHEET = 'xl/worksheets/sheet1.xml'


/** opens a workbook that the check takes as it is */
async function open(spec: BookSpec): Promise<Opened> {
  const src = await book(spec)
  expect(await problems(src)).toEqual([])
  return openBook(src)
}
/** saves, and the check finds nothing wrong in what was saved */
async function saved(o: Opened) {
  const out = await o.save()
  expect(await problems(out.blob)).toEqual([])
  return out
}
const call = (o: Opened, method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) as Promise<any>
const op = (o: Opened, x: unknown, sheet = 0) => call(o, 'xlsx.sheetOp', sheet, x)
const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })

describe('number formats with bare letters (#1204)', () => {
  test('letters that are no code are written in quotes, and show as before', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[40, 1234]]) }] })
    await call(o, 'xlsx.format', 0, range('A1'), { numFmt: '0 kg' })
    await call(o, 'xlsx.format', 0, range('B1'), { numFmt: '#,##0 VND' })
    // (a D read as the day made a date of it)
    expect([await o.shown(0, 0, 0), await o.shown(0, 0, 1)]).toEqual(['40 kg', '1,234 VND'])
    const styles = await (await saved(o)).text('xl/styles.xml')
    expect(styles).toContain('formatCode="0 &quot;kg&quot;"')
    expect(styles).toContain('formatCode="#,##0 &quot;VND&quot;"')
  })

  test('which letters are quoted', () => {
    const cases: [string, string][] = [
      ['#,##0 đ', '#,##0 "đ"'],
      ['0.00 m²', '0.00 "m"²'],
      ['0 h', '0 "h"'],
      ['[Red]0 USD;(0 USD)', '[Red]0 "USD";(0 "USD")'],
      ['yyyy-mm-ddThh:mm', 'yyyy-mm-dd"T"hh:mm'],
      ['yyyy年m月d日', 'yyyy"年"m"月"d"日"'],
      ['0 đồng', '0 "đồng"'],
      ['General kg', 'General "kg"'],
    ]
    for (const [code, want] of cases) expect(quotedFormat(code)).toBe(want)
    for (const code of [...Object.values(BUILTIN_FORMATS).filter((c) => !/[年月时]/.test(c.replace(/"[^"]*"/g, ''))), ...FIELD_FORMATS, 'mm:ss.0', 'h:mm AM/PM', '[h]:mm:ss.00', 'aaaa', 'e', '[$-411]ggge"年"m"月"', '0.00E+00', '"kg" 0', '0\\ \\k', '_(* #,##0_)', '[$€-407] #,##0']) {
      expect(quotedFormat(code)).toBe(code)
      expect(badFormat(code)).toBe(false)
    }
    for (const [code] of cases) {
      expect(badFormat(code)).toBe(true)
      expect(badFormat(quotedFormat(code))).toBe(false)
    }
    // the letters show the same quoted
    for (const code of ['0 kg', '#,##0 đ']) expect(formatValue(12.5, quotedFormat(code)).text).toBe(formatValue(12.5, code).text)
  })
})

describe('a sparkline whose cells are gone (#1208)', () => {
  const line = (f: string, cell: string) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${cell}</xm:sqref></x14:sparkline>`
  const make = (group = '', attrs = '') =>
    open({
      sheets: [
        { name: 'Report', rows: rows([['a', 'b']]), tail: `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup${attrs}>${group}<x14:sparklines>${line('Data!A1:C1', 'B1')}${line('Data!A2:C2', 'B2')}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>` },
        { name: 'Data', rows: rows([[1, 2, 3], [4, 5, 6], [7, 8, 9]]) },
      ],
    })

  test('its rows deleted: no formula, as Excel writes it; Undo gives it back', async () => {
    const o = await make()
    await o.load(1)
    await op(o, { op: 'deleteRows', at: 0, n: 1 }, 1)
    expect(await (await saved(o)).text(SHEET)).toContain('<x14:sparkline><xm:sqref>B1</xm:sqref></x14:sparkline>')
    expect((await call(o, 'xlsx.sparklines', 0)).list.map((s: any) => [s.r, s.values])).toEqual([[1, [4, 5, 6]]])
    await call(o, 'xlsx.undo')
    expect(await (await saved(o)).text(SHEET)).toContain('<xm:f>Data!A1:C1</xm:f>')
  })

  test('its columns deleted, and the dates of a date axis', async () => {
    const o = await make('<xm:f>Data!A3:C3</xm:f>', ' dateAxis="1"')
    await o.load(1)
    await op(o, { op: 'deleteRows', at: 2, n: 1 }, 1)
    const xml = await (await saved(o)).text(SHEET)
    expect(xml).not.toContain('dateAxis')
    expect(xml).toContain('<xm:f>Data!A1:C1</xm:f>')
    await op(o, { op: 'deleteCols', at: 0, n: 3 }, 1)
    expect(await (await saved(o)).text(SHEET)).not.toContain('<xm:f>')
  })

  test('the sheet of the dates deleted', async () => {
    const o = await make('<xm:f>Data!A3:C3</xm:f>', ' dateAxis="1"')
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 1 })
    await saved(o)
  })
})
