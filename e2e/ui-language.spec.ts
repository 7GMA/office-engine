/** The language of the interface: said to the browser, and in the names of keys (#378) */
import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** every tooltip and accessible name on the page */
const labels = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-root [title], .de-root [aria-label]')].flatMap((e) => [e.getAttribute('title'), e.getAttribute('aria-label')]).filter((x): x is string => !!x))
const ENGLISH = /\b(?:Ctrl|Shift|Enter)\b/

describe('#378 German interface', () => {
  test.if(process.platform !== 'darwin')('the keys have their German names, in tooltips and menus', async () => {
    for (const file of ['sample.docx', 'sample.xlsx', 'sample.pptx']) {
      const v = await viewer({ src: `samples/${file}`, editable: true, onSave: true, texts: 'de', locale: 'de-DE' }, { viewport: { width: 1700, height: 1000 } })
      await v.page.locator('.de-ebar').waitFor()
      const all = await labels(v)
      expect(all).toContain('Rückgängig (Strg+Z)')
      expect(all).toContain('Kopie speichern (Strg+S)')
      expect(all.filter((l) => ENGLISH.test(l))).toEqual([])
      if (file === 'sample.docx') {
        await v.page.locator('.de-page .de-p', { hasText: 'Quarterly Report' }).last().click({ button: 'right' })
        const hints = await v.page.locator('.de-ctx-hint').allInnerTexts()
        expect(hints).toContain('Strg+Umschalt+V')
        expect(hints.filter((l) => ENGLISH.test(l))).toEqual([])
      }
      expect(v.errors).toEqual([])
    }
  })

  test('the root says German, the text of the document stays in the language of the page', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, texts: 'de', locale: 'en-US' })
    const lang = (sel: string) => v.page.locator(sel).first().evaluate((e) => e.closest('[lang]')?.getAttribute('lang'))
    expect(await lang('.de-root')).toBe('de-DE')
    expect(await lang('.de-ebar')).toBe('de-DE')
    expect(await lang('.de-page .de-p')).toBe(await v.page.evaluate(() => document.documentElement.lang))
    await v.page.evaluate(() => (window as unknown as { __setLanguage(l: string): void }).__setLanguage('en'))
    await v.page.locator('.de-root[lang=en]').waitFor()
  })

  test('without texts of its own the interface is English, whatever the locale of its numbers', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', locale: 'de-DE' })
    expect(await v.page.locator('.de-root').getAttribute('lang')).toBe('en')
  })
})
