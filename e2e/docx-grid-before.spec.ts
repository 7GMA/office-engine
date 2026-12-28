/** Rows of a table that start after its first column (w:gridBefore) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer } from './harness'

useBrowser()

const serve = async (body: string, params = {}, parts = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}

test('a row that starts after the first column is under its columns, on a page of its own too (#213)', async () => {
  const left = (r: number) => (r ? `<w:gridBefore w:val="${r}"/><w:wBefore w:w="${r * 3000}" w:type="dxa"/>` : '')
  const v = await serve(table([['a', 'b', 'c'], ['e', 'f'], ['i']], { widths: [3000, 3000, 3000], trPr: left }) + para(''))
  const at = () => v.page.evaluate(() => Object.fromEntries([...document.querySelectorAll('.de-tbl td')].filter((x) => x.textContent!.trim()).map((x) => [x.textContent, Math.round(x.getBoundingClientRect().x)])))
  const x = await at()
  expect([x.e, x.f, x.i]).toEqual([x.b, x.c, x.c])
  // the cells of the row still take what is typed, and the row stays where it is
  await v.selectText('e', 'end')
  await v.page.keyboard.type('E')
  const t = (await docxBlocks((await v.save()).bytes)).find((b) => b.t === 'tbl')!
  expect((t as Extract<typeof t, { t: 'tbl' }>).rows.map((r) => [r.before ?? 0, r.cells.length])).toEqual([[0, 3], [1, 2], [2, 1]])
  expect(v.errors).toEqual([])
})
