/** The File menu of a mail with attachments of long names stays in the window, their extensions in view (#845) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const LONG = 'Quarterly_report_'.repeat(8).slice(0, 116) + '.pdf'
const WORDS = 'Minutes of the meeting about the budget '.repeat(6).slice(0, 203) + '.docx'

/** the File menu of a mail with files of these names, in a window `width` wide */
async function menu(names: string[], width: number, own = '100%') {
  const eml = ['Subject: Files', 'Content-Type: multipart/mixed; boundary=m', '', '--m', 'Content-Type: text/plain', '', 'See attached.', ...names.flatMap((n) => ['--m', 'Content-Type: application/octet-stream', `Content-Disposition: attachment; filename*=UTF-8''${encodeURIComponent(n)}`, '', 'x']), '--m--', ''].join('\r\n')
  const v = await viewer({ src: `data:message/rfc822;base64,${Buffer.from(eml).toString('base64')}`, name: 'm.eml' }, { viewport: { width, height: 800 } })
  await v.page.getByText('See attached.').first().waitFor()
  await v.page.evaluate((w) => ((document.querySelector('.de-root') as HTMLElement).style.width = w), own)
  await v.page.locator('.de-dd.de-file').click()
  const pop = v.page.locator('.de-dd-pop')
  await pop.waitFor()
  const box = async () => {
    const b = (await pop.boundingBox())!
    return { left: b.x, right: b.x + b.width, width: b.width }
  }
  return { v, pop, box }
}

test('long names: the menu is in the window, the end of the names is shown, the whole name is the tooltip', async () => {
  for (const width of [360, 900, 1280]) {
    const { v, pop, box } = await menu([LONG, WORDS, 'photo.jpg'], width)
    await v.page.waitForFunction(() => document.querySelector('.de-dd-pop')!.getBoundingClientRect().left >= 7)
    const { left, right, width: w } = await box()
    expect(left).toBeGreaterThanOrEqual(7)
    expect(right).toBeLessThanOrEqual(width - 7)
    expect(w).toBeLessThanOrEqual(420)
    for (const [name, end] of [[LONG, 'y_repo.pdf'], [WORDS, 'et Min.docx']]) {
      const entry = pop.getByRole('option').filter({ hasText: name })
      const [e, last] = [(await entry.boundingBox())!, (await entry.getByText(end, { exact: true }).boundingBox())!]
      expect(last.x + last.width).toBeLessThan(e.x + e.width)
      await entry.hover()
      expect(await entry.getAttribute('title')).toBe(name)
    }
    const short = pop.getByRole('option').filter({ hasText: 'photo.jpg' })
    await short.hover()
    expect(await short.getAttribute('title')).toBe('')
    const got = v.page.waitForEvent('download')
    await pop.getByRole('option').filter({ hasText: LONG }).click()
    expect((await got).suggestedFilename()).toBe(LONG)
    expect(v.errors).toEqual([])
  }
})

test('short names: the menu is as wide as its longest line', async () => {
  const { box } = await menu(['a.txt'], 900)
  expect((await box()).width).toBeLessThan(330)
})

test('a viewer narrower than the window: the menu is inside of it', async () => {
  const { box } = await menu([LONG], 900, '330px')
  const { left, right } = await box()
  expect(left).toBeGreaterThanOrEqual(7)
  expect(right).toBeLessThanOrEqual(323)
})
