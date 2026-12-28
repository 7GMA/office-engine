/** Another paper size for a document with a landscape section (#758) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('Page setup: another paper leaves the landscape section landscape, turning turns all; undo and redo (#758)', async () => {
  const sect = (w: number, h: number, more = '') => `<w:pgSz w:w="${w}" w:h="${h}"${more}/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/>`
  const A5 = [8391, 11906] as const
  const body = para('tall', `<w:sectPr>${sect(...A5)}</w:sectPr>`) + para('wide', `<w:sectPr>${sect(A5[1], A5[0], ' w:orient="landscape"')}</w:sectPr>`) + para('end')
  const b64 = Buffer.from(await (await bareDocx(body, { sectPr: sect(...A5) })).arrayBuffer()).toString('base64')
  const v = await viewer({ editable: true }, { wait: false, viewport: { width: 1200, height: 1400 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 0.5 }), b64)
  await v.ready('docx')
  /** waits until the pages have these sizes (pt) */
  const sizes = (...want: [number, number][]) =>
    v.page.waitForFunction(
      (w) => {
        const pages = [...document.querySelectorAll<HTMLElement>('.de-page')].map((p) => [p.offsetWidth, p.offsetHeight].map((x) => (x / 0.5) * 0.75))
        return pages.length === w.length && pages.every((p, i) => p.every((x, k) => Math.abs(x - w[i][k]) < 3))
      },
      want,
      { timeout: 10_000 },
    )
  const turned = ([w, h]: [number, number]): [number, number] => [h, w]
  const [a5, letter]: [number, number][] = [[419.5, 595.3], [612, 792]]
  const [a5l, letterL] = [turned(a5), turned(letter)]
  await sizes(a5, a5l, a5)

  const setup = async (act: (dlg: ReturnType<typeof v.page.locator>) => Promise<unknown>) => {
    await v.btn('Page setup').click()
    const dlg = v.page.locator('form[aria-label="Page setup"]')
    await act(dlg)
    await dlg.getByRole('button', { name: 'Apply' }).click()
  }
  await setup((dlg) => dlg.locator('select[aria-label="Paper size"]').selectOption('letter'))
  await sizes(letter, letterL, letter)
  await v.btn('Undo').click()
  await sizes(a5, a5l, a5)
  await v.btn('Redo').click()
  await sizes(letter, letterL, letter)
  await setup((dlg) => dlg.getByText('Landscape').click())
  await sizes(letterL, letterL, letterL)
  await v.btn('Undo').click()
  await sizes(letter, letterL, letter)
  expect(v.errors).toEqual([])
})
