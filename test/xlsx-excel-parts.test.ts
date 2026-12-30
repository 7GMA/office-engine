/** Parts of a saved workbook that agree with each other and with what Excel takes (#1204 #1208–#1212 #1243 #1247 #1283) */
import { describe, expect, test } from 'bun:test'
import { BUILTIN_FORMATS, formatValue, quotedFormat } from '../src/core/xlsx/numfmt'
import { FIELD_FORMATS } from '../src/core/convert'
import { badFormat, problems } from './xlsx-valid'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'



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
