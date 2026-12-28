/** A percentage edited again, picked from a list or replaced in keeps its size: 150% is not 1.5% (#624) */
import { describe, expect, test } from 'bun:test'
import { percentText, readTyped } from '../src/core/number-input'
import { isPercentFormat } from '../src/core/xlsx/numfmt'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0_%"/><numFmt numFmtId="165" formatCode="0.0&quot; %&quot;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  '<cellXfs count="5"><xf/><xf numFmtId="9" applyNumberFormat="1"/><xf numFmtId="10" applyNumberFormat="1"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/></cellXfs></styleSheet>'
const cell = async (o: Opened, ref: string) => (await o.engine.call('xlsx.cell', [0, at(ref).r, at(ref).c])) as { value: string; type: string }
const value = async (o: Opened, ref: string) => Number((await cell(o, ref)).value)
const open = (grid: Parameters<typeof rows>[0], after = '') => book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(grid), tail: after }] }).then((b) => openBook(b))

describe('the text a percentage is edited as', () => {
  test('its value times 100 and a %, in the separators of the locale', () => {
    const text = (n: number, locale?: string) => percentText(n, locale)
    expect([1.5, 1, 0.5, 0.125, 0, -0.05, -2.5, 0.07, 0.29, 1.1, 0.0005, 12345].map((n) => text(n))).toEqual(['150%', '100%', '50%', '12.5%', '0%', '-5%', '-250%', '7%', '29%', '110%', '0.05%', '1234500%'])
    expect(text(0.125, 'de-DE')).toBe('12,5%')
    expect(text(1.5, 'ar-EG')).toBe('150%')
    // 15 digits, never an exponent
    expect(text(1 / 3)).toBe('33.3333333333333%')
    expect(text(2 / 3)).toBe('66.6666666666667%')
    expect(text(1e-9)).toBe('0.0000001%')
    expect(text(1.25e-10)).toBe('0.0000000125%')
    expect(text(1e20)).toBe('10000000000000000000000%')
    expect(text(1e300)).toBeUndefined()
    expect(text(1e-300)).toBeUndefined()
  })

  test('it reads back as the same value, in every kind of locale', () => {
    const wrong: unknown[] = []
    for (const locale of [undefined, 'en-US', 'de-DE', 'fr-FR', 'sv-SE', 'de-CH', 'en-IN', 'tr-TR', 'ar-EG', 'fa-IR', 'hi-IN', 'vi-VN'])
      for (let i = -3000; i <= 30000; i += 7) {
        const n = i / 1000
        const t = readTyped(percentText(n, locale)!, locale)
        if (t?.kind !== 'percent' || Math.abs(t.value / 100 - n) > Math.abs(n) * 1e-15) wrong.push([locale, n, t])
      }
    expect(wrong).toEqual([])
  })

  test('which formats show a percentage', () => {
    expect(['0%', '0.00%', '#,##0%;[Red]-0%', '0" "%', '[>=1]0%;0.0%'].map(isPercentFormat)).toEqual([true, true, true, true, true])
    // quoted, escaped, or a space as wide as the sign
    expect(['0', 'General', '', '0" %"', '0\\%', '#,##0_%', '0.0_%_)'].map(isPercentFormat)).toEqual([false, false, false, false, false, false, false])
  })
})

test('what the editor offers, changed or entered as it is, is that percentage; a number typed is read as before', async () => {
  const o = await open([[{ s: 1, v: 1.5 }, { s: 1, v: 1 }, { s: 2, v: 0.125 }, { s: 3, v: 50 }, { s: 1, v: 0 }]])
  await o.set(0, 'A1', '155%')
  await o.set(0, 'B1', '100% ')
  await o.set(0, 'C1', '-112.5%')
  expect([await value(o, 'A1'), await value(o, 'B1'), await value(o, 'C1')]).toEqual([1.55, 1, -1.125])
  await o.set(0, 'A1', '50')
  await o.set(0, 'B1', '0.5')
  // (the format pads by the width of a %: it shows no percentages)
  await o.set(0, 'D1', '60')
  expect([await value(o, 'A1'), await value(o, 'B1'), await value(o, 'D1')]).toEqual([0.5, 0.5, 60])
})

test('Find & Replace works on a percentage as it is shown', async () => {
  const grid = () => open([[{ s: 1, v: 1.5 }, { s: 1, v: 0.55 }, { s: 2, v: -5 }, 1.5, { s: 3, v: 5 }]])
  const all = async (o: Opened) => [await value(o, 'A1'), await value(o, 'B1'), await value(o, 'C1'), await value(o, 'D1'), await value(o, 'E1')]
  let o = await grid()
  await o.engine.call('xlsx.replace', [0, '5', '6'])
  expect(await all(o)).toEqual([1.6, 0.66, -6, 1.6, 6])
  expect(await o.shown(0, 0, 0)).toBe('160%')
  await o.engine.call('xlsx.undo', [])
  expect(await all(o)).toEqual([1.5, 0.55, -5, 1.5, 5])
  // the whole of it, with and without its sign
  await o.engine.call('xlsx.replace', [0, '150%', '75%', { whole: true }])
  expect(await value(o, 'A1')).toBe(0.75)
  await o.engine.call('xlsx.replace', [0, '75', '225'])
  expect(await value(o, 'A1')).toBe(2.25)
  // a text put in its place is a text
  o = await grid()
  await o.engine.call('xlsx.replace', [0, '150%', 'none'])
  expect((await cell(o, 'A1')).type).toBe('string')
})

test('a percentage of 100% or more picked from a list is that value', async () => {
  const list = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="C1"><formula1>$A$1:$A$4</formula1></dataValidation></dataValidations>'
  const o = await open([[{ s: 1, v: 1.555 }, null, { s: 1, v: 0 }], [{ s: 1, v: 1.5 }], [{ s: 1, v: 0.123 }], [2.25]], list)
  const l = (await o.engine.call('xlsx.listValues', [0, 0, 2])) as { values: string[]; inputs: string[] }
  const got: number[] = []
  for (const input of l.inputs) {
    await o.engine.call('xlsx.set', [0, [{ r: 0, c: 2, input }], { year: 0, validate: true }])
    got.push(await value(o, 'C1'))
  }
  expect(got).toEqual([1.555, 1.5, 0.123, 2.25])
})
