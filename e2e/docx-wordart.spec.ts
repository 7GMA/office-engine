/** Text watermarks and WordArt on screen (#322) */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const TYPE = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136"><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
const FLOAT = 'position:absolute;margin-left:0;margin-top:0;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin;'
const art = (text: string, style: string, rest = 'fillcolor="silver"', fill = '<v:fill opacity=".5"/>') =>
  `<w:r><w:pict>${TYPE}<v:shape id="W" o:spid="_x0000_s2049" type="#_x0000_t136" style="${style}" ${rest} stroked="f">${fill}<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="${text}"/></v:shape></w:pict></w:r>`
/** as Word puts it into a header: in a content control of its own */
const mark = (text: string, style = `width:400pt;height:100pt;rotation:315;${FLOAT}`) => `<w:p><w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${art(text, style)}</w:sdtContent></w:sdt><w:r><w:t>Head</w:t></w:r></w:p>`
const lines = (n: number) => Array.from({ length: n }, (_, i) => para(`Body ${i + 1}`)).join('')
const PAPER = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

async function open(body: string, heads: string[] = [], sectPr = PAPER, params: Record<string, unknown> = {}) {
  const blob = await bareDocx(body, {
    sectPr,
    files: Object.fromEntries(heads.map((x, i) => [`word/h${i + 1}.xml`, wordPart('hdr', x)])),
    rels: heads.map((_, i) => `<Relationship Id="h${i + 1}" Type="${REL}/header" Target="h${i + 1}.xml"/>`).join(''),
  })
  const bytes = Buffer.from(await blob.arrayBuffer())
  return viewer({ src: 'gen/art.docx', controller: true, ...params }, { viewport: { width: 1200, height: 900 }, setup: async (v) => void (await v.page.route('**/gen/art.docx', (r) => r.fulfill({ body: bytes }))) })
}
const ref = (n: number) => `<w:headerReference w:type="default" r:id="h${n}"/>`

describe('docx watermarks and WordArt', () => {
  test('a watermark is behind the text in the middle of every page, turned, faded, as wide as its shape', async () => {
    const v = await open(lines(120), [mark('DRAFT')], ref(1) + PAPER)
    for (const n of [1, 2]) {
      await v.page.evaluate((n) => window.__ctl.gotoPage(n), n)
      const at = v.page.locator(`.de-page[data-page="${n}"]`)
      await at.locator('.de-hf svg text').waitFor()
      await v.page.waitForFunction((n) => {
        const pg = document.querySelector(`.de-page[data-page="${n}"]`)!
        const [p, t] = [pg.getBoundingClientRect(), pg.querySelector('.de-hf svg text')!.getBoundingClientRect()]
        const k = p.width / 816
        return Math.abs((t.left + t.right) / 2 - (p.left + p.right) / 2) < 12 * k && Math.abs((t.top + t.bottom) / 2 - (p.top + p.bottom) / 2) < 25 * k
      }, n)
      const got = await at.evaluate((pg) => {
        const text = pg.querySelector<SVGTextElement>('.de-hf svg text')!
        const g = text.parentElement!
        const m = text.getScreenCTM()!
        const z = pg.getBoundingClientRect().width / 816
        return {
          text: text.textContent, wide: Math.round(text.getComputedTextLength()), turned: Math.round((Math.atan2(m.b, m.a) * 180) / Math.PI), scale: Math.hypot(m.a, m.b) / z,
          fill: getComputedStyle(g).fill, opacity: getComputedStyle(g).opacity, layer: getComputedStyle(g.closest('.de-float')!).zIndex,
        }
      })
      expect(got.text).toBe('DRAFT')
      expect(Math.abs(got.wide * got.scale - 533)).toBeLessThan(4)
      expect([got.turned, got.fill, got.opacity, got.layer]).toEqual([-45, 'rgb(192, 192, 192)', '0.5', '-1'])
    }
    expect(v.errors).toEqual([])
  })

  test('each section has its own; it takes no room, and a click on it is one on the text', async () => {
    const plain = await open(lines(80), ['<w:p><w:r><w:t>Head</w:t></w:r></w:p>'], ref(1) + PAPER)
    const count = (v: typeof plain) => v.page.evaluate(() => window.__ctl.snapshot().page!.count)
    const v = await open(`${lines(80)}<w:p><w:pPr><w:sectPr>${ref(1)}${PAPER}</w:sectPr></w:pPr></w:p>${para('Last')}`, [mark('DRAFT'), mark('SECRET')], ref(2) + PAPER, { editable: true })
    await v.page.waitForFunction(() => window.__ctl.snapshot().page!.count > 1)
    expect(await count(v)).toBe((await count(plain)) + 1)
    expect(await v.page.locator('.de-page[data-page="1"] .de-hf svg text').textContent()).toBe('DRAFT')
    const hit = await v.page.locator('.de-page[data-page="1"] .de-hf svg text').evaluate((t) => {
      const r = t.getBoundingClientRect()
      return !!document.elementFromPoint((r.left + r.right) / 2, Math.min(innerHeight - 60, (r.top + r.bottom) / 2))?.closest('.de-float')
    })
    expect(hit).toBe(false)
    await v.page.evaluate(() => window.__ctl.gotoPage(window.__ctl.snapshot().page!.count))
    await v.page.locator('.de-hf svg text', { hasText: 'SECRET' }).waitFor()
    expect(v.errors).toEqual([])
  })

  test('WordArt of the text stands in the line at its size, and is there in what is saved', async () => {
    const v = await open(`<w:p>${art('Sale&#10;today', 'width:150pt;height:60pt', 'fillcolor="red"', '')}</w:p>${para('after')}`, [], PAPER, { editable: true, onSave: true })
    const got = await v.page.locator('.de-page-body svg').first().evaluate((svg) => {
      const z = document.querySelector('.de-page')!.getBoundingClientRect().width / 816
      const line = svg.closest('.de-p')!.getBoundingClientRect().height / z
      return { line, texts: [...svg.querySelectorAll('text')].map((t) => t.textContent), fill: getComputedStyle(svg.querySelector('g')!).fill }
    })
    expect(got.texts).toEqual(['Sale', 'today'])
    expect(got.fill).toBe('rgb(255, 0, 0)')
    expect(got.line).toBeGreaterThanOrEqual(80)
    expect(got.line).toBeLessThan(105)
    await v.selectText('after', 'end')
    await v.page.keyboard.type(' all')
    const { bytes } = await v.save()
    expect(bytes.length).toBeGreaterThan(0)
    const again = await viewer({ src: 'gen/again.docx' }, { setup: async (w) => void (await w.page.route('**/gen/again.docx', (r) => r.fulfill({ body: Buffer.from(bytes) }))) })
    expect(await again.page.locator('.de-page-body svg text').allTextContents()).toEqual(['Sale', 'today'])
    expect(await again.page.locator('.de-page-body').first().innerText()).toContain('after all')
    expect(v.errors).toEqual([])
  })
})
