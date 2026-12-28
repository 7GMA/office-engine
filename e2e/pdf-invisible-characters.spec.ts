/** Direction marks, joiners and variation selectors in the PDF of a document (#786) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { buildFont } from '../test/font-tables'
import { openFile, READY, useBrowser, viewer } from './harness'

useBrowser()

/** a–z and the space, and a box for a joiner and two direction marks, as Arial has a thin line for them; nothing for U+FE0F */
const FONT = buildFont({
  family: 'Marks',
  advances: [600, 250, ...Array<number>(26).fill(500), 300],
  chars: [[0x20, 1], ...Array.from({ length: 26 }, (_, i) => [0x61 + i, 2 + i] as [number, number]), [0x200d, 28], [0x200e, 28], [0x200f, 28]],
})

/** the first page of a text's PDF as it is painted, and the text in it */
async function page(text: string, font: boolean) {
  const { engine } = await openFile(await bareDocx(para(text), { rPrDefault: '<w:rFonts w:ascii="Marks" w:hAnsi="Marks"/><w:sz w:val="40"/>' }))
  if (font) await engine.call('fonts.set', [[{ family: 'Marks', src: FONT }]])
  const pdf = (await engine.call('pdf', [{}])) as Blob
  const v = await viewer({ src: `data:application/pdf;base64,${Buffer.from(await pdf.arrayBuffer()).toString('base64')}`, name: 'case.pdf' })
  await v.page.waitForSelector(READY.pdf)
  const painted = () => v.page.evaluate(() => document.querySelector<HTMLCanvasElement>('.de-pdf-page canvas')?.toDataURL() ?? '')
  let now = await painted()
  for (let was = ''; was !== now; now = await painted()) {
    was = now
    await v.page.waitForTimeout(200)
  }
  return { painted: now, text: await v.page.locator('.de-pdf-page .textLayer').innerText(), errors: v.errors }
}

test('a PDF looks as if they were not there, in a font with signs for them and in Helvetica (#786)', async () => {
  for (const font of [true, false]) {
    const marks = await page('abc\u200edef\u200f a\u200db\u200cc x\ufe0f ok', font)
    const plain = await page('abcdef abc x ok', font)
    expect(marks.painted.length).toBeGreaterThan(1000)
    expect(marks.painted === plain.painted).toBe(true)
    expect(marks.text.replace(/[^a-z ]/g, '').trim()).toBe('abcdef abc x ok')
    expect([...marks.errors, ...plain.errors]).toEqual([])
  }
})
