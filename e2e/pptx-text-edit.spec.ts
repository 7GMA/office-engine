/** The commands on the text of a slide, by their keys and buttons (#818 #821 #822 #823 #824 #694 #695) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string, rPr = '') => `<a:r><a:rPr lang="en-US"${rPr}/><a:t>${text}</a:t></a:r>`
/** a text box at `y` px of the slide (`data-top` is its id: 10, 11…) */
const box = (id: number, y: number, paras: string, body = '', style = '', fill = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="${y * 9525}"/><a:ext cx="6000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>` +
  `<p:txBody><a:bodyPr>${body}</a:bodyPr><a:lstStyle>${style}</a:lstStyle>${paras}</p:txBody></p:sp>`

/** the sample's first slide with these boxes in place of its own shapes */
async function open(...boxes: string[]) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + boxes.join('') + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/text.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/text.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const shape = (v: Viewer, k: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${k + 10}"]`)
const enter = async (v: Viewer, k: number) => {
  await shape(v, k).click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
}
const slideXml = async (v: Viewer) => strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
const texts = async (v: Viewer) => [...(await slideXml(v)).matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])
/** longer than the pause after which what was typed is written and typing begins a new step */
const pause = (v: Viewer) => v.page.waitForTimeout(1800)
const key = (v: Viewer, k: string) => v.page.keyboard.press(k)
const shows = (v: Viewer, k: number, text: string) => v.page.waitForFunction(([s, t]) => document.querySelector(`[data-slide="1"] [data-top="${s}"]`)?.textContent === t, [String(k + 10), text] as const)
const anchored = async (v: Viewer) => / anchor="b"/.test(await slideXml(v))
const settled = (v: Viewer) => v.page.waitForTimeout(700)

test('Undo in a box takes back the last action: the alignment, then what was typed before it; Redo brings both (#818)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('Title 1')}</a:p>`))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await key(v, 'ArrowLeft')
  await v.page.keyboard.type('ABC ')
  await pause(v)
  await v.pick('Vertical align', 'Bottom')
  await settled(v)
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  expect(await texts(v)).toEqual(['ABC Title 1'])
  expect(await anchored(v)).toBe(false)
  await key(v, 'ControlOrMeta+z')
  await shows(v, 0, 'Title 1')
  await key(v, 'ControlOrMeta+y')
  await shows(v, 0, 'ABC Title 1')
  await key(v, 'ControlOrMeta+y')
  await settled(v)
  expect(await anchored(v)).toBe(true)
  expect(v.errors).toEqual([])
})

test('Undo in another box, by the key and by the button, takes back what was typed in the first (#818)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('First')}</a:p>`), box(11, 300, `<a:p>${run('Second')}</a:p>`))
  for (const by of ['key', 'button']) {
    await enter(v, 0)
    await key(v, 'ControlOrMeta+a')
    await key(v, 'ArrowRight')
    await v.page.keyboard.type(' WRONG')
    await enter(v, 1)
    if (by === 'key') await key(v, 'ControlOrMeta+z')
    else await v.btn('Undo').click()
    await shows(v, 0, 'First')
    expect(await texts(v)).toEqual(['First', 'Second'])
  }
  expect(v.errors).toEqual([])
})

test('Undo with nothing anywhere to take back leaves the text open; with all typing undone it goes on to what was before (#818)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('First')}</a:p>`), box(11, 300, `<a:p>${run('Second')}</a:p>`))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  await v.page.keyboard.type('!')
  await pause(v)
  await key(v, 'ControlOrMeta+z')
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  expect(await v.page.locator('.de-txt-edit').count()).toBe(1)
  // typed in the second box after the first: two presses in the second take both back, one each
  await v.page.keyboard.type('!')
  await enter(v, 1)
  await v.page.keyboard.type('?')
  await pause(v)
  await key(v, 'ControlOrMeta+z')
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  expect((await texts(v)).join('|')).not.toContain('!')
  expect((await texts(v)).join('|')).not.toContain('?')
  expect(v.errors).toEqual([])
})

test('the size buttons step each run from its own size (#821); a shrunk box says and takes the size of the file (#694)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('Total ', ' sz="2400"')}${run('1,250', ' sz="4000"')}</a:p>`), box(11, 300, `<a:p>${run('Item one', ' sz="3200"')}</a:p>`, '<a:normAutofit fontScale="62500"/>'))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await v.btn('Increase font size').click()
  await settled(v)
  expect((await slideXml(v)).match(/ sz="\d+"/g)!.slice(0, 2)).toEqual([' sz="2800"', ' sz="4400"'])

  await enter(v, 1)
  await key(v, 'ControlOrMeta+a')
  const size = v.page.getByRole('textbox', { name: 'Font size' })
  const drawn = () => v.page.locator('.de-txt-edit [data-o]').first().evaluate((e) => parseFloat(getComputedStyle(e).fontSize))
  expect(await size.inputValue()).toBe('32')
  const before = await drawn()
  await v.btn('Increase font size').click()
  await settled(v)
  expect(await size.inputValue()).toBe('36')
  expect(await drawn()).toBeGreaterThan(before)
  expect(await slideXml(v)).toContain('sz="3600"')
  await size.fill('24')
  await size.press('Enter')
  await settled(v)
  expect(await slideXml(v)).toContain('sz="2400"')
  expect(await drawn()).toBeCloseTo(20, 0)
  expect(v.errors).toEqual([])
})

test('typed into an empty box on a dark fill, the text has its colour from the first letter; a box emptied keeps its look (#695)', async () => {
  const white = '<a:lvl1pPr><a:defRPr sz="3200"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr>'
  const v = await open(
    box(10, 100, '<a:p><a:endParaRPr lang="en-US"/></a:p>', '', white, '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'),
    box(11, 300, `<a:p>${run('Revenue', ' sz="4400" b="1"')}</a:p>`),
  )
  await enter(v, 0)
  const look = () => v.page.locator('.de-txt-edit [data-o]').first().evaluate((e) => [getComputedStyle(e).color, getComputedStyle(e).fontSize, getComputedStyle(e).fontWeight])
  // (the empty place itself, where the caret and a composition are: its color)
  expect((await look())[0]).toBe('rgb(255, 255, 255)')
  await v.page.keyboard.type('P')
  expect((await look())[0]).toBe('rgb(255, 255, 255)')

  await enter(v, 1)
  const full = await look()
  await key(v, 'ControlOrMeta+a')
  await key(v, 'Backspace')
  // (empty: the color and the size; the weight is the typed text's)
  expect((await look()).slice(0, 2)).toEqual(full.slice(0, 2))
  await settled(v)
  await v.page.keyboard.type('Cost')
  expect(await look()).toEqual(full)
  await settled(v)
  expect(await slideXml(v)).toContain('<a:r><a:rPr lang="en-US" sz="4400" b="1"/><a:t>Cost</a:t></a:r>')
  expect(v.errors).toEqual([])
})

test('Ctrl+B and Clear formatting reach the slide number of a line (#824, #823)', async () => {
  const field = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US" sz="4000"/><a:t>1</a:t></a:fld>'
  const v = await open(box(10, 100, `<a:p>${run('Page ', ' sz="4000"')}${field}</a:p>`))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await key(v, 'ControlOrMeta+b')
  await settled(v)
  expect((await slideXml(v)).match(/ b="1"/g)).toHaveLength(2)
  await v.btn('Clear formatting').click()
  await settled(v)
  const xml = await slideXml(v)
  expect(xml).not.toContain(' sz="')
  expect(xml).not.toContain(' b="')
  expect(xml).toContain('type="slidenum"><a:rPr lang="en-US"/>')
  expect(v.errors).toEqual([])
})

test('select all stays one through keys that move nothing: the empty last paragraph is centred, and its end made bold', async () => {
  const p = (text: string) => `<a:p>${text ? run(text) : ''}</a:p>`
  const v = await open(box(10, 100, p('One') + p('Two') + p('')))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await settled(v)
  await key(v, 'ControlOrMeta+c')
  await key(v, 'F8')
  await key(v, 'ControlOrMeta+Shift+c')
  await v.btn('Center').click()
  await key(v, 'ControlOrMeta+c')
  await v.btn('Bold').click()
  await settled(v)
  const xml = await slideXml(v)
  expect(xml.match(/algn="ctr"/g)).toHaveLength(3)
  expect(xml).toMatch(/<a:endParaRPr[^>]* b="1"/)
  // moved away and selected again by hand down to the empty paragraph: that one is not selected
  await v.page.locator('.de-txt-edit [data-pa="0"]').click({ position: { x: 1, y: 8 } })
  await key(v, 'Shift+ArrowDown')
  await key(v, 'Shift+ArrowDown')
  await settled(v)
  await v.btn('Align right').click()
  await settled(v)
  const after = await slideXml(v)
  expect([after.match(/algn="r"/g)?.length, after.match(/algn="ctr"/g)?.length]).toEqual([2, 1])
  expect(v.errors).toEqual([])
})

test('a select-all that Undo gives back is one again: the empty last paragraph is centred with the rest', async () => {
  const p = (text: string) => `<a:p>${text ? run(text) : ''}</a:p>`
  const v = await open(box(10, 100, p('One') + p('Two') + p('')))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await settled(v)
  await v.page.keyboard.type('x')
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  await v.btn('Center').click()
  await settled(v)
  expect((await slideXml(v)).match(/algn="ctr"/g)).toHaveLength(3)
  expect(v.errors).toEqual([])
})
