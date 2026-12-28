import { describe, expect, test } from 'bun:test'
import { closeFormula, formulaContext, formulaFunctions, isBookName, rangeText, suggestWords } from '../src/core/xlsx/formula/assist'
import { argSlot, commonFunctions, functionCatalog, functionInfo, suggestFunctions } from '../src/core/xlsx/formula/catalog'
import { supportedFunctions } from '../src/core/xlsx/formula'

const ctx = (t: string, caret = t.length) => formulaContext(t, caret)

describe('formula catalog', () => {
  test('covers every implemented function', () => {
    const names = new Set(functionCatalog().map((f) => f.name))
    // (SINGLE and ANCHORARRAY are how a file writes the operators @ and #)
    const missing = supportedFunctions().filter((n) => n !== 'SINGLE' && n !== 'ANCHORARRAY' && !names.has(n))
    expect(missing).toEqual([])
  })
  test('prefix suggestions', () => {
    expect(suggestFunctions('su').map((f) => f.name)).toEqual(['SUBSTITUTE', 'SUBTOTAL', 'SUM', 'SUMIF', 'SUMIFS', 'SUMPRODUCT', 'SUMSQ', 'SUMX2MY2', 'SUMX2PY2', 'SUMXMY2'])
    expect(suggestFunctions('sumi', 8).map((f) => f.name)).toEqual(['SUMIF', 'SUMIFS'])
    expect(suggestFunctions('')).toEqual([])
    expect(suggestFunctions('zz')).toEqual([])
  })
  test('functions offered when a formula begins', () => {
    const names = (recent?: string[], limit?: number) => commonFunctions(recent, limit).map((f) => f.name)
    expect(names()).toEqual(['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF'])
    // the ones entered last come first, each once; a name the catalog does not have is left out
    expect(names(['xlookup', 'MAX', 'MYFUNC', 'XLOOKUP'])).toEqual(['XLOOKUP', 'MAX', 'SUM', 'AVERAGE', 'COUNT', 'MIN', 'IF', 'VLOOKUP'])
    expect(names(['TODAY', 'NOW', 'PI'], 2)).toEqual(['TODAY', 'NOW'])
    // as many as asked for, whatever was entered: the common ones fill the list
    expect(names(['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF'].reverse())).toHaveLength(8)
    expect(names([], 12)).toHaveLength(12)
  })
  test('argument slots', () => {
    const sum = functionInfo('sum')!
    expect([0, 1, 2, 5].map((i) => argSlot(sum, i))).toEqual([0, 1, 1, 1])
    const sumifs = functionInfo('SUMIFS')!
    expect([0, 1, 2, 3, 4].map((i) => argSlot(sumifs, i))).toEqual([0, 1, 2, 1, 2])
    const vl = functionInfo('VLOOKUP')!
    expect(argSlot(vl, 3)).toBe(3)
    expect(argSlot(vl, 4)).toBe(-1)
  })
})

describe('functions of a formula', () => {
  test('each once, upper case, in the order written', () => {
    expect(formulaFunctions('=if(SUM(A1:A3)>0,max(B1,Sum(C1:C2)),0)')).toEqual(['IF', 'SUM', 'MAX'])
    expect(formulaFunctions('=A1+B2*3')).toEqual([])
    expect(formulaFunctions('=_xlfn.XLOOKUP(A1,B:B,C:C)')).toEqual(['XLOOKUP'])
    // a name is not a call, a text is not a formula
    expect(formulaFunctions('=sum+Total')).toEqual([])
    expect(formulaFunctions('SUM(A1)')).toEqual([])
    expect(formulaFunctions('="SUM(A1)"&T(A1)')).toEqual(['T'])
  })
  test('a formula that cannot be read to its end: as far as it can', () => {
    expect(formulaFunctions('=IF(A1,"open')).toEqual(['IF'])
    expect(formulaFunctions('=SUM(A1)+?+MAX(B1)')).toEqual(['SUM'])
    expect(formulaFunctions('=')).toEqual([])
  })
})

describe('formula context', () => {
  test('word to autocomplete', () => {
    expect(ctx('=su').word).toEqual({ s: 1, e: 3, text: 'su', call: false })
    expect(ctx('=A1+VLO').word?.text).toBe('VLO')
    expect(ctx('=SUM(').word).toBeUndefined()
    expect(ctx('="su').word).toBeUndefined()
    expect(ctx('=Sheet1!A').word).toBeUndefined()
    // caret inside an existing call name
    expect(ctx('=SUM(A1)', 3).word).toEqual({ s: 1, e: 4, text: 'SU', call: true })
    expect(ctx('abc').word).toBeUndefined()
  })
  test('enclosing call and argument index', () => {
    expect(ctx('=SUM(').call).toEqual({ name: 'SUM', arg: 0 })
    expect(ctx('=IF(A1>0,"x",').call).toEqual({ name: 'IF', arg: 2 })
    expect(ctx('=IF(SUM(A1,B2),').call).toEqual({ name: 'IF', arg: 1 })
    expect(ctx('=IF(SUM(A1,B2').call).toEqual({ name: 'SUM', arg: 1 })
    expect(ctx('=SUM((A1+').call).toEqual({ name: 'SUM', arg: 0 })
    expect(ctx('=SUM(A1)').call).toBeUndefined()
    // inside an unterminated string the call is still known
    expect(ctx('=CONCAT(A1,"ab').call).toEqual({ name: 'CONCAT', arg: 1 })
  })
  test('pointable positions', () => {
    expect(ctx('=').pointable).toBe(true)
    expect(ctx('=SUM(').pointable).toBe(true)
    expect(ctx('=A1+').pointable).toBe(true)
    expect(ctx('=SUM(A1,').pointable).toBe(true)
    expect(ctx('=A1:').pointable).toBe(true)
    expect(ctx('=A1').pointable).toBe(false)
    expect(ctx('=SUM(A1)').pointable).toBe(false)
    expect(ctx('=SUM()', 5).pointable).toBe(true)
    expect(ctx('=SUM(B2)', 5).pointable).toBe(false)
    expect(ctx('="ab').pointable).toBe(false)
    expect(ctx('=5%').pointable).toBe(false)
    expect(ctx('abc').pointable).toBe(false)
  })
  test('reference spans', () => {
    const r = ctx("=SUM(A1:B3,'My Sheet'!C2)+$D$4").refs
    expect(r.map((x) => x.text)).toEqual(['A1:B3', "'My Sheet'!C2", '$D$4'])
    expect(r[1].ref.sheet).toBe('My Sheet')
    expect(r[0]).toMatchObject({ s: 5, e: 10 })
    expect(r[0].ref).toMatchObject({ r0: 0, c0: 0, r1: 2, c1: 1 })
    // refs before a syntax error are still found
    expect(ctx('=A1+B2+"x').refs.map((x) => x.text)).toEqual(['A1', 'B2'])
  })
})

describe('helpers', () => {
  test('rangeText', () => {
    expect(rangeText(0, 0, 0, 0)).toBe('A1')
    expect(rangeText(4, 2, 1, 0)).toBe('A2:C5')
    expect(rangeText(0, 3, 1048575, 3)).toBe('D:D')
    expect(rangeText(2, 0, 4, 16383)).toBe('3:5')
    expect(rangeText(0, 0, 0, 0, 'Sheet2')).toBe('Sheet2!A1')
    expect(rangeText(0, 0, 1, 1, 'My Sheet')).toBe("'My Sheet'!A1:B2")
  })
  test('closeFormula', () => {
    expect(closeFormula('=SUM(A1:A3')).toBe('=SUM(A1:A3)')
    expect(closeFormula('=IF(A1>0,SUM(B1')).toBe('=IF(A1>0,SUM(B1))')
    expect(closeFormula('=CONCAT("ab')).toBe('=CONCAT("ab")')
    expect(closeFormula('=SUM(A1)')).toBe('=SUM(A1)')
    expect(closeFormula('abc(')).toBe('abc(')
    expect(closeFormula("=round(c3*1.1,1)+sheet2!a1+'my s'!$b$2:c3+true")).toBe("=ROUND(C3*1.1,1)+sheet2!A1+'my s'!$B$2:C3+TRUE")
    expect(closeFormula('=if(a1="abc",x')).toBe('=IF(A1="abc",x)')
  })
})

describe('what a word of a formula may become (#414)', () => {
  const names = [{ name: 'Days', of: 'Sheet1!$B$3' }, { name: 'Rate', of: 'Sheet1!$B$1' }, { name: 'RateOld', of: '0.1' }, { name: 'Ratios', of: 'Data!A1:B9' }]
  const words = (typed: string, limit = 8) => suggestWords(typed, names, limit).map((s) => (s.of === undefined ? s.name + '(' : s.name))
  test('the names of the workbook, the one typed first, then the functions', () => {
    expect(words('rat')).toEqual(['Rate', 'RateOld', 'Ratios', 'RATE('])
    expect(words('RateO')).toEqual(['RateOld'])
    expect(words('days')).toEqual(['Days', 'DAYS(', 'DAYS360('])
    expect(words('')).toEqual([])
    expect(suggestWords('ratio', names, 8)[0]).toMatchObject({ name: 'Ratios', of: 'Data!A1:B9', args: [] })
  })
  test('a whole function comes before names that only start like it', () => {
    const more = [...names, { name: 'Max_Value', of: '1' }, { name: 'Sum_Total', of: '1' }].sort((a, b) => (a.name < b.name ? -1 : 1))
    expect(suggestWords('max', more, 8).slice(0, 2).map((s) => s.name)).toEqual(['MAX', 'Max_Value'])
    expect(suggestWords('su', more, 8)[0].name).toBe('Sum_Total')
  })
  test('a word in any alphabet is one', () => {
    for (const w of ['Tỷ', 'Ür', '\\pa', 'Doanh.thu']) expect(formulaContext('=1+' + w, 3 + w.length).word?.text).toBe(w)
    expect(formulaContext('=1+2', 4).word).toBeUndefined()
  })
  test('a reference typed is one; the word of an area or of a table with its column is not offered for', () => {
    const word = (text: string, caret = text.length) => formulaContext(text, caret).word
    expect(word('=1+Q1')).toEqual({ s: 3, e: 5, text: 'Q1', call: false, ref: true })
    expect(word('=Q12', 3)).toMatchObject({ text: 'Q1', ref: true })
    expect(word('=log10')).toMatchObject({ text: 'log10', ref: true })
    expect(word('=Q1_')?.ref).toBeUndefined()
    expect(word('=LOG10(')).toBeUndefined()
    expect(word('=SUM(Table1[Qty])', 11)).toBeUndefined()
    expect(word('=SUM(Tab', 8)?.text).toBe('Tab')
    expect(word('=SUM(Q1:Q5)', 7)).toBeUndefined()
  })
  test('found by the alphabet among many', () => {
    const many = Array.from({ length: 60_000 }, (_, i) => ({ name: `N_${String(i).padStart(5, '0')}`, of: '1' }))
    expect(suggestWords('n_4321', many, 8).map((s) => s.name)).toEqual([0, 1, 2, 3, 4, 5, 6, 7].map((i) => `N_4321${i}`))
    expect(suggestWords('N_59999', many, 8).map((s) => s.name)).toEqual(['N_59999'])
    expect(suggestWords('z', many, 8).every((s) => s.of === undefined)).toBe(true)
    expect(isBookName('n_00000', many) && !isBookName('n_', many)).toBe(true)
    const from = performance.now()
    for (let i = 0; i < 100; i++) suggestWords('n_4321', many, 8)
    // (a few ms; 2 s when each looks through all of them)
    expect(performance.now() - from).toBeLessThan(500)
  })
  test('many names do not take the place of the functions, few functions leave it to the names', () => {
    const many = Array.from({ length: 20 }, (_, i) => ({ name: `Sum_${i}`, of: '1' }))
    expect(suggestWords('su', many, 8).filter((s) => s.of === undefined)).toHaveLength(4)
    expect(suggestWords('sum_', many, 8)).toHaveLength(8)
  })
  test('a whole name is one, a part of it is not', () => {
    expect(['RATE', 'rate', 'Rat', 'SUM'].map((w) => isBookName(w, names))).toEqual([true, true, false, false])
  })
})
