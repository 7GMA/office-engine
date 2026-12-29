/** The notes of a PDF file: sticky notes and the text of highlights, drawings, stamps (#392) */
import { describe, expect, test } from 'bun:test'
import { notedPdf } from '../test/pdf-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const highlight = (more = '') => `<< /Type /Annot /Subtype /Highlight /Rect [100 695 220 720] /QuadPoints [100 720 220 720 100 695 220 695] /C [1 1 0] ${more} >>`
const sticky = (more = '') => `<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] ${more} >>`

const open = (body: Uint8Array, params: Record<string, unknown> = {}, viewport = { width: 1000, height: 900 }) =>
  viewer({ src: 'gen/notes.pdf', name: 'notes.pdf', controller: 1, ...params }, { viewport, setup: (v) => v.ctx.route('**/gen/*', (r) => r.fulfill({ body: Buffer.from(body) })) })
const marks = (v: Viewer, page = 1) => v.page.locator(`.de-pdf-page[data-page="${page}"] .de-pdf-note`)
const card = (v: Viewer) => v.page.locator('.de-pdf-card')
const middle = async (v: Viewer, sel: string) => {
  const b = (await v.page.locator(sel).first().boundingBox())!
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
}
/** where a point of the page (points from its bottom left) is on the screen */
const at = async (v: Viewer, x: number, y: number) => {
  const b = (await v.page.locator('.de-pdf-page').first().boundingBox())!
  return { x: b.x + (x / 595) * b.width, y: b.y + ((842 - y) / 842) * b.height }
}

describe('the notes of a PDF file (#392)', () => {
  test('a sticky note without a picture of its own has a mark, and a highlight too: each opens its text', async () => {
    const v = await open(notedPdf([[highlight('/Contents (Which May?) /T (Ann) /M (D:20260504101500Z)'), sticky('/Contents (See the contract\rand the letter) /T (Bo) /C [0.4 0.8 1]'), highlight('/T (Cy)')]]))
    // (the highlight that nobody wrote anything to has none)
    await marks(v).nth(1).waitFor()
    expect(await marks(v).count()).toBe(2)
    expect(await marks(v).nth(0).getAttribute('aria-label')).toBe('Note by Ann: Which May?')
    const note = marks(v).nth(1)
    // it stands where the file says, in its color
    const [is, want] = [await middle(v, '.de-pdf-note-note'), await at(v, 311, 649)]
    expect(Math.abs(is.x - want.x) + Math.abs(is.y - want.y)).toBeLessThan(3)
    expect(await note.locator('svg').evaluate((el) => getComputedStyle(el).fill)).toBe('rgb(102, 204, 255)')
    await note.click()
    expect(await card(v).locator('.de-pdf-card-text').innerText()).toBe('See the contract\nand the letter')
    expect(await card(v).locator('strong').innerText()).toBe('Bo')
    // the other one in its place, then a press elsewhere
    await marks(v).nth(0).click()
    expect(await card(v).count()).toBe(1)
    expect(await card(v).innerText()).toContain('Which May?')
    expect(await card(v).locator('time').getAttribute('datetime')).toBe('2026-05-04T10:15:00.000Z')
    await v.page.mouse.click(500, 700)
    await card(v).waitFor({ state: 'detached' })
    // a double click leaves it open, a click later closes it
    await note.dblclick()
    expect(await card(v).count()).toBe(1)
    await v.page.waitForTimeout(600)
    await note.click()
    await card(v).waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
  })

  test('a click on the marked text opens its note; the text is still selected with the mouse', async () => {
    const v = await open(notedPdf([[highlight('/Contents (Which May?)')]]))
    await marks(v).first().waitFor()
    const p = await at(v, 150, 707)
    await v.page.mouse.click(p.x, p.y)
    expect(await card(v).innerText()).toContain('Which May?')
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    const [from, to] = [await at(v, 101, 707), await at(v, 215, 707)]
    await v.page.mouse.move(from.x, from.y)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 8 })
    await v.page.mouse.up()
    expect(await v.page.evaluate(() => getSelection()!.toString())).toMatch(/^The price/)
    expect(await card(v).count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('by keyboard: Tab to a mark, Enter, Escape back to it, Tab on to the next', async () => {
    const v = await open(notedPdf([[highlight('/Contents (First)'), sticky('/Contents (Second)')]]))
    await marks(v).nth(1).waitFor()
    await v.page.locator('.de-pdf').focus()
    const on = () => v.page.evaluate(() => document.activeElement?.getAttribute('aria-label'))
    await v.page.keyboard.press('Tab')
    expect(await on()).toBe('Note: First')
    await v.page.keyboard.press('Enter')
    await card(v).waitFor()
    expect(await v.page.evaluate(() => document.activeElement?.getAttribute('role'))).toBe('dialog')
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    expect(await on()).toBe('Note: First')
    await v.page.keyboard.press('Enter')
    await card(v).waitFor()
    await v.page.keyboard.press('Tab')
    expect(await on()).toBe('Note: Second')
    expect(await card(v).count()).toBe(0)
  })

  test('replies are in the card of what they answer; a state, a part of a group, a text box and a hidden note have no mark', async () => {
    const v = await open(
      notedPdf([[
        sticky('/Contents (Is this right?) /T (Ann) /M (D:20260504100000Z)'), // 10
        '<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] /IRT 12 0 R /Contents (Thanks) /T (Ann) /M (D:20260504120000Z) >>', // a reply to the reply
        '<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] /IRT 10 0 R /F 30 /Contents (Yes) /T (Bo) /M (D:20260504110000Z) >>', // 12
        '<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] /IRT 10 0 R /StateModel (Review) /State (Accepted) /Contents (Accepted set by Cy) /T (Cy) >>',
        '<< /Type /Annot /Subtype /Caret /Rect [220 590 230 610] /Contents (two years) /T (Dee) >>', // 14
        '<< /Type /Annot /Subtype /StrikeOut /Rect [100 595 220 620] /QuadPoints [100 620 220 620 100 595 220 595] /IRT 14 0 R /RT /Group >>',
        '<< /Type /Annot /Subtype /FreeText /Rect [100 400 300 440] /DA (/Helv 12 Tf 0 g) /Contents (on the page itself) >>',
        '<< /Type /Annot /Subtype /Text /Rect [400 640 420 660] /F 2 /Contents (hidden) >>',
      ]]),
    )
    await marks(v).nth(1).waitFor()
    expect(await marks(v).count()).toBe(2)
    await marks(v).nth(0).click()
    expect(await card(v).locator('.de-pdf-card-text').allInnerTexts()).toEqual(['Is this right?', 'Yes', 'Thanks'])
    // (the text struck out is of the note at its end)
    const p = await at(v, 150, 607)
    await v.page.mouse.click(p.x, p.y)
    await v.page.waitForFunction(() => document.querySelector('.de-pdf-card-text')?.textContent === 'two years')
    expect(v.errors).toEqual([])
  })

  test('the card is in view: at the edges, on a phone, with a long text, through a zoom; on a turned page the mark is in its place', async () => {
    const long = Array.from({ length: 80 }, (_, i) => `line ${i + 1}`).join('\\n')
    const v = await open(notedPdf([['<< /Type /Annot /Subtype /Text /Rect [590 5 612 27] /Contents (at the edge) >>', sticky(`/Contents (${long})`)]]), {}, { width: 320, height: 480 })
    await marks(v).first().waitFor()
    const inView = async () => {
      const [b, s] = [(await card(v).boundingBox())!, (await v.page.locator('.de-pdf').boundingBox())!]
      expect(b.x).toBeGreaterThanOrEqual(s.x)
      expect(b.x + b.width).toBeLessThanOrEqual(s.x + s.width)
      expect(b.y).toBeGreaterThanOrEqual(s.y)
      expect(b.y + b.height).toBeLessThanOrEqual(s.y + s.height)
    }
    await marks(v).nth(1).click()
    await inView()
    await v.page.keyboard.press('End')
    await v.page.waitForFunction(() => { const c = document.querySelector('.de-pdf-card')!; return c.scrollTop > 100 && c.scrollTop + c.clientHeight >= c.scrollHeight - 2 })
    await v.page.evaluate(() => window.__ctl.setZoom(1.5))
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('Escape')
    await v.page.evaluate(() => window.__ctl.setZoom('fit'))
    // (the zoom control lies over that corner here)
    await marks(v).first().focus()
    await v.page.keyboard.press('Enter')
    await card(v).waitFor()
    await inView()
    const [m, p] = [(await marks(v).first().boundingBox())!, (await v.page.locator('.de-pdf-page').boundingBox())!]
    expect(m.x + m.width).toBeLessThanOrEqual(p.x + p.width + 0.5)
    expect(m.y + m.height).toBeLessThanOrEqual(p.y + p.height + 0.5)

    // turned a quarter to the right: what was at the left is at the top
    const w = await open(notedPdf([[highlight('/Contents (x)'), sticky('/Contents (y)')]], 90))
    await marks(w).nth(1).waitFor()
    const [n, b] = [await middle(w, '.de-pdf-note-note'), (await w.page.locator('.de-pdf-page').boundingBox())!]
    expect(Math.abs((n.x - b.x) / b.width - 649 / 842)).toBeLessThan(0.01)
    expect(Math.abs((n.y - b.y) / b.height - 311 / 595)).toBeLessThan(0.01)
    expect(v.errors).toEqual([])
  })

  test('in a file with pages of different widths the mark and the card are where the note is, at Fit and at a zoom', async () => {
    const widths = [595, 1400, 300]
    const v = await open(notedPdf(widths.map((w) => [`<< /Type /Annot /Subtype /Text /Rect [${w / 2 - 10} 640 ${w / 2 + 10} 660] /Contents (of ${w}) >>`]), 0, widths), {}, { width: 700, height: 800 })
    for (const zoom of ['fit', 0.5, 1.5] as const) {
      await v.page.evaluate((z) => window.__ctl.setZoom(z), zoom)
      for (const [i, w] of widths.entries()) {
        await v.page.evaluate((n) => window.__ctl.gotoPage(n), i + 1)
        await marks(v, i + 1).waitFor()
        await marks(v, i + 1).evaluate((el) => el.scrollIntoView({ block: 'center', inline: 'center' }))
        await v.page.waitForTimeout(200)
        await marks(v, i + 1).focus()
        await v.page.keyboard.press('Enter')
        await card(v).waitFor()
        expect(await card(v).innerText()).toContain(`of ${w}`)
        const [c, m, p] = await Promise.all([card(v), marks(v, i + 1), v.page.locator(`.de-pdf-page[data-page="${i + 1}"]`)].map(async (x) => (await x.boundingBox())!))
        // the mark at the middle of its page
        expect(Math.abs((m.x + m.width / 2 - p.x) / p.width - 0.5)).toBeLessThan(0.02)
        // the card right under (or over) the place of the note, which is larger than its mark at 150 %, and over it from side to side
        expect(Math.min(Math.abs(c.y - m.y - m.height), Math.abs(m.y - c.y - c.height))).toBeLessThan(20)
        expect(c.x).toBeLessThanOrEqual(m.x + m.width)
        expect(c.x + c.width).toBeGreaterThanOrEqual(m.x)
        await v.page.keyboard.press('Escape')
      }
    }
    expect(v.errors).toEqual([])
  })

  test('comments={false} hides them, and a note is on its own page', async () => {
    const body = notedPdf([[], [sticky('/Contents (page two)')]])
    const v = await open(body)
    await v.page.evaluate(() => window.__ctl.gotoPage(2))
    await marks(v, 2).waitFor()
    expect(await marks(v, 1).count()).toBe(0)
    await marks(v, 2).click()
    const [b, m] = [(await card(v).boundingBox())!, (await marks(v, 2).boundingBox())!]
    expect(Math.abs(b.y - (m.y + m.height))).toBeLessThan(12)
    const w = await open(body, { comments: false })
    await w.page.evaluate(() => window.__ctl.gotoPage(2))
    await w.page.locator('.de-pdf-page[data-page="2"] canvas').waitFor()
    await w.page.waitForTimeout(300)
    expect(await marks(w, 2).count()).toBe(0)
  })

  test('the keyboard stays in the pages when the page of the mark, or the card, goes', async () => {
    const v = await open(notedPdf([[highlight('/Contents (Which May?)')], [], []]))
    await marks(v).first().waitFor()
    const p = await at(v, 150, 707)
    await v.page.mouse.click(p.x, p.y)
    await card(v).waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('End')
    await marks(v).first().waitFor({ state: 'detached' })
    await v.page.keyboard.press('Home')
    await marks(v).first().waitFor()
    expect(await v.page.evaluate(() => document.querySelector('.de-pdf')!.scrollTop)).toBe(0)
    // hidden by the host while one is open: it does not come back with the marks
    await marks(v).first().click()
    await card(v).waitFor()
    await v.page.evaluate(() => window.__setProps({ comments: false }))
    await card(v).waitFor({ state: 'detached' })
    expect(await v.page.evaluate(() => document.activeElement!.classList.contains('de-pdf'))).toBe(true)
    await v.page.evaluate(() => window.__setProps({ comments: undefined }))
    await marks(v).first().waitFor()
    expect(await card(v).count()).toBe(0)
  })

  test('a mark does not lie over a link beside the highlight', async () => {
    const link = '<< /Type /Annot /Subtype /Link /Rect [217 716 225 726] /Border [0 0 0] /A << /S /URI /URI (https://example.net/) >> >>'
    const v = await open(notedPdf([[link, highlight('/Contents (note)')]]))
    await marks(v).first().waitFor()
    const p = await at(v, 221, 721)
    expect(await v.page.evaluate(({ x, y }) => document.elementFromPoint(x, y)!.closest('a')?.getAttribute('href'), p)).toBe('https://example.net/')
    await marks(v).first().click()
    expect(await card(v).innerText()).toContain('note')
  })

  test('thousands of replies, each to the one before it, are one thread, and the page is shown at once', async () => {
    const v = await open(notedPdf([Array.from({ length: 16000 }, (_, i) => sticky(`/Contents (n${i}) ${i ? `/IRT ${9 + i} 0 R` : ''}`))]))
    const t = performance.now()
    await marks(v).first().waitFor()
    // (20 s where each reply was followed up to the first note)
    expect(performance.now() - t).toBeLessThan(10_000)
    expect(await marks(v).count()).toBe(1)
  })
})
