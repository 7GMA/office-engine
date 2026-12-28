/** a picture button of a message: nothing is fetched, its alternative text is there and leads where the button did (#275) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const BODY =
  '<p>Hello</p><a href="https://example.com/confirm"><img src="https://example.com/btn.png" alt="Confirm your booking" width="200" height="40"></a>' +
  '<p>Bye <img src="https://example.com/l.png" alt="Acme Ltd"><img src="https://example.com/open.gif" width="1" height="1" alt="seen-by"></p>'

for (const [name, text] of [
  ['booking.eml', `From: a@example.org\r\nSubject: Your booking\r\nContent-Type: text/html\r\n\r\n${BODY}`],
  ['booking.html', `<!doctype html><html><body>${BODY}</body></html>`],
]) {
  test(`${name}: the words of the button are its link, those of a picture in a sentence stand in it`, async () => {
    const fetched: string[] = []
    const v = await viewer({}, { setup: (v) => v.page.route('https://**/*', (r) => (fetched.push(r.request().url()), r.abort())) })
    await v.page.evaluate(([t, n]) => window.__setProps({ src: new Blob([t]), name: n }), [text, name] as const)
    await v.ready('docx')
    const link = v.page.locator('.de-page-inner a', { hasText: 'Confirm your booking' })
    await link.waitFor()
    expect([await link.innerText(), await link.getAttribute('href')]).toEqual(['[Confirm your booking]', 'https://example.com/confirm'])
    const shown = await v.pagesText()
    expect(shown).toContain('Bye [Acme Ltd]')
    expect(shown).not.toContain('seen-by')
    expect(fetched).toEqual([])
    expect(v.errors).toEqual([])
  })
}
