import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxBlocks, paraText, PNG, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

async function open(body: string) {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.page.locator('.de-page td').first().waitFor()
  return v
}

/** pastes `html` through the beforeinput the browser sends for Ctrl+V; `png`: with a picture of the cells, as Excel does */
async function paste(v: Viewer, html: string, png?: string) {
  await v.page.evaluate(
    ([x, b64]) => {
      const dt = new DataTransfer()
      dt.setData('text/html', x!)
      dt.setData('text/plain', 'plain')
      if (b64) dt.items.add(new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], 'image.png', { type: 'image/png' }))
      document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
    },
    [html, png] as const,
  )
  await v.page.waitForTimeout(300)
}
const cells = (rows: string[][]) => `<html><body><table>${rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join('')}</tr>`).join('')}</table></body></html>`

const text = (bs: Block[]) => bs.map((b) => (b.t === 'p' ? paraText(b as Paragraph) : `[${b.t}]`)).join('|')
const saved = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).filter((b): b is Table => b.t === 'tbl').map((t) => t.rows.map((r) => r.cells.map((c) => text(c.blocks))))
const shown = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-page tr')].map((tr) => [...tr.querySelectorAll('td')].map((td) => td.innerText.trim())))

const six = () => open(para('top') + table([['A1', 'B1', 'C1'], ['A2', 'B2', 'C2']]) + para('end'))

describe('cells pasted into a table (#340)', () => {
  test('fill its cells from the caret, in one step; rows and columns it lacks are added', async () => {
    const v = await six()
    await v.selectText('A1', 'start')
    await paste(v, cells([['x1', 'y1'], ['x2', 'y2']]))
    const once = [['x1', 'y1', 'C1'], ['x2', 'y2', 'C2']]
    expect(await shown(v)).toEqual(once)
    expect(await saved(v)).toEqual([once])
    // the caret is after what was pasted
    await v.page.keyboard.insertText('!')
    await v.page.waitForTimeout(150)
    expect((await shown(v))[1][1]).toBe('y2!')

    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(200)
    expect(await saved(v)).toEqual([[['A1', 'B1', 'C1'], ['A2', 'B2', 'C2']]])
    await v.page.keyboard.press('ControlOrMeta+Shift+z')
    await v.page.waitForTimeout(200)
    expect(await saved(v)).toEqual([once])

    await v.selectText('C2', 'end')
    await paste(v, cells([['p', 'q'], ['r', ''], ['s', 't']]))
    expect(await saved(v)).toEqual([[['x1', 'y1', 'C1', ''], ['x2', 'y2', 'p', 'q'], ['', '', 'r', ''], ['', '', 's', 't']]])
    expect(v.errors).toEqual([])
  })

  test('the picture Excel gives with them is not pasted; a single cell, or text beside a table, is text', async () => {
    const v = await six()
    await v.selectText('B1', 'end')
    await paste(v, cells([['1', '2']]), PNG.toString('base64'))
    expect(await saved(v)).toEqual([[['A1', '1', '2'], ['A2', 'B2', 'C2']]])
    await v.selectText('A1', 'end')
    await paste(v, cells([['x']]))
    await v.selectText('A2', 'end')
    await paste(v, `<p>note</p>${cells([['1', '2']])}`)
    expect((await saved(v))[0].map((r) => r[0])).toEqual(['A1x', 'A2note|1\t2'])
    expect(v.errors).toEqual([])
  })

  test('while changes are tracked, what the cells held stays as deleted text', async () => {
    const v = await six()
    await v.selectText('A1', 'start')
    await v.btn('Track changes').click()
    await v.page.waitForTimeout(150)
    await paste(v, cells([['x1', 'y1']]))
    const t = (await docxBlocks((await v.save()).bytes)).find((b): b is Table => b.t === 'tbl')!
    expect((t.rows[0].cells[0].blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, r.tc?.k] : []))).toEqual([['A1', 'del'], ['x1', 'ins']])
    expect((t.rows[0].cells[2].blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, r.tc?.k] : []))).toEqual([['C1', undefined]])
    expect(v.errors).toEqual([])
  })

  test('copied, cut and pasted with the keys in the editor itself: the tinted cells and no others', async () => {
    const rows = [['A1', 'B1', 'C1'], ['A2', 'B2', 'C2'], ['A3', 'B3', 'C3']]
    const v = await open(para('top') + table(rows) + para('mid') + table([['z1', 'z2', 'z3'], ['z4', 'z5', 'z6'], ['z7', 'z8', 'z9']]) + para('end'))
    const keys = async (k: string) => {
      await v.page.keyboard.press(`ControlOrMeta+${k}`)
      await v.page.waitForTimeout(250)
    }
    const drag = async (from: string, to: string) => {
      const at = async (text: string) => (await v.page.locator('.de-page td', { hasText: text }).first().boundingBox())!
      const [a, b] = [await at(from), await at(to)]
      await v.page.mouse.move(a.x + a.width / 2, a.y + a.height / 2)
      await v.page.mouse.down()
      await v.page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 5 })
      await v.page.mouse.up()
      await v.page.waitForTimeout(150)
    }
    await drag('B1', 'B3')
    await keys('c')
    await v.selectText('z2', 'start')
    await keys('v')
    expect(await saved(v)).toEqual([rows, [['z1', 'B1', 'z3'], ['z4', 'B2', 'z6'], ['z7', 'B3', 'z9']]])
    await keys('z')
    expect((await saved(v))[1][0]).toEqual(['z1', 'z2', 'z3'])

    await drag('B2', 'C3')
    await keys('x')
    expect((await saved(v))[0]).toEqual([['A1', 'B1', 'C1'], ['A2', '', ''], ['A3', '', '']])
    await v.selectText('z5', 'start')
    await keys('v')
    expect((await saved(v))[1]).toEqual([['z1', 'z2', 'z3'], ['z4', 'B2', 'C2'], ['z7', 'B3', 'C3']])
    await keys('z')
    await keys('z')
    expect((await saved(v))[0]).toEqual(rows)
    expect(v.errors).toEqual([])
  })
})
