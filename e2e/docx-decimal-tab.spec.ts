/** Decimal tab stops: figures aligned on the decimal symbol of the document (#318) */
import { expect, test } from 'bun:test'
import { bareDocx, type DocxParts } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const line = (label: string, ...runs: string[]) =>
  `<w:p><w:pPr><w:tabs><w:tab w:val="decimal" w:pos="4320"/></w:tabs></w:pPr><w:r><w:t>${label}</w:t></w:r><w:r><w:tab/></w:r>${runs.map((t, i) => `<w:r>${i % 2 ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t>${t}</w:t></w:r>`).join('')}</w:p>`

const serve = async (body: string, parts: DocxParts) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true })
}

/** where the first `n` characters after the tab of each line end, pt from the text margin */
const ends = (v: Viewer, heads: string[]) =>
  v.page.evaluate((list) => {
    return [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p, i) => {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      let text = ''
      const nodes: [Text, number][] = []
      for (let t = walker.nextNode(); t; t = walker.nextNode()) (nodes.push([t as Text, text.length]), (text += t.nodeValue))
      const at = text.indexOf(list[i], text.indexOf('\t')) + list[i].length - 1
      const [node, from] = nodes.filter(([, o]) => o <= at).at(-1)!
      const r = document.createRange()
      r.setStart(node, at - from)
      r.setEnd(node, at - from + 1)
      const box = p.getBoundingClientRect()
      return Math.round((r.getBoundingClientRect().right - box.left) / ((box.width / p.offsetWidth) * (96 / 72)))
    })
  }, heads)

test('a decimal tab aligns on the decimal symbol, not on the thousands separator (#318)', async () => {
  const v = await serve(line('n1', '1,234.50') + line('n2', '7.5') + line('n3', '100') + line('n4', '1,234', '.50') + line('n5', '12,', '345'), { settings: '<w:decimalSymbol w:val="."/><w:listSeparator w:val=","/>' })
  expect(await ends(v, ['1,234', '7', '100', '1,234', '12,345'])).toEqual([216, 216, 216, 216, 216])
  // typed: the number moves with its symbol
  await v.selectText('100', 'end')
  await v.page.keyboard.type(',000.25')
  await v.page.waitForTimeout(300)
  expect(await ends(v, ['1,234', '7', '100,000', '1,234', '12,345'])).toEqual([216, 216, 216, 216, 216])
  expect(v.errors).toEqual([])

  const comma = await serve(line('n1', '1.234,5') + line('n2', '7,5') + line('n3', '1.234'), { settings: '<w:decimalSymbol w:val=","/><w:listSeparator w:val=";"/>' })
  expect(await ends(comma, ['1.234', '7', '1.234'])).toEqual([216, 216, 216])
  expect(comma.errors).toEqual([])
})
