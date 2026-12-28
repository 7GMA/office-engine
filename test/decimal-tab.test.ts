/** What a decimal tab stop aligns on: the decimal symbol of the document, never a grouping character (#318) */
import { expect, test } from 'bun:test'
import { decimalAt } from '../src/core/decimal'
import { readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, type DocxParts } from './docx-builder'

/** the text before the place `decimalAt` finds */
const before = (text: string, symbol?: string) => {
  const at = decimalAt(text, symbol)
  return at < 0 ? text : text.slice(0, at)
}

test('the last decimal symbol of the number, and its end when it has none', () => {
  expect(['1,234.50', '7.5', '100', '1,234', '$ 1,234,567.8 net', '.5', '100.', '5. of 12.5', '1.5.', '1,234.', '3,5', ''].map((t) => before(t, '.'))).toEqual(['1,234', '7', '100', '1,234', '$ 1,234,567', '', '100', '5. of 12', '1', '1,234', '3,5', ''])
  expect(['1.234,5', '7,5', '1.234.567', '12,5 (13,75)', '100,'].map((t) => before(t, ','))).toEqual(['1.234', '7', '1.234.567', '12', '100'])
  expect(before('1,234/50', '/')).toBe('1,234')
})

test('where nothing says the symbol, the number does', () => {
  expect(['1,234.50', '1.234,50', '3,5', '3.5', '0.125', '1,234', '1,234,567', '1.234.567', '1.234.567,8', '1234,567', '0,125', '-0,125', '12,5.', '1,234.', '1.234.567.', '100', 'a, b'].map((t) => before(t))).toEqual(['1,234', '1.234', '3', '3', '0', '1,234', '1,234,567', '1.234.567', '1.234.567', '1234', '0', '-0', '12', '1,234', '1.234.567', '100', 'a, b'])
  // (a long text is read once)
  const t0 = performance.now()
  for (const t of ['1'.repeat(300_000), '1.'.repeat(150_000), '.'.repeat(300_000), '1,'.repeat(150_000) + 'x']) decimalAt(t)
  expect(performance.now() - t0).toBeLessThan(1000)
})

test('the symbol is the one of the settings, else that of the language of the text; a damaged one says nothing', async () => {
  const symbol = async (parts: DocxParts) => {
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(para('x'), parts))))
    return (await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))).meta.decimal
  }
  const set = (v: string) => `<w:decimalSymbol w:val="${v}"/><w:listSeparator w:val=";"/>`
  const lang = (l: string) => `<w:lang w:val="${l}"/>`
  expect(await symbol({ settings: set(',') })).toBe(',')
  expect(await symbol({ settings: set('.'), rPrDefault: lang('de-DE') })).toBe('.')
  expect(await symbol({ rPrDefault: lang('de-DE') })).toBe(',')
  expect(await symbol({ settings: '', rPrDefault: lang('en-US') })).toBe('.')
  expect(await symbol({})).toBeUndefined()
  expect(await symbol({ rPrDefault: lang('not_a language') })).toBeUndefined()
  // (its own digits are not those of the text here)
  expect(await symbol({ rPrDefault: lang('fa-IR') })).toBeUndefined()
  for (const bad of ['', ' ', '1', 'x', '..', '&quot;', '\\']) expect(await symbol({ settings: set(bad), rPrDefault: lang('de-DE') })).toBe(',')
})
