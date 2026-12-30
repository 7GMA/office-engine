/**
 * Editing round a float that takes no room: its character is in the text and nothing of it is there to see, so the keys
 * pass over it, Backspace and Delete select it before they delete it, and a click selects it where it is drawn.
 */
import { describe, expect, test } from 'bun:test'
import { bareDocx, type DocxParts } from '../test/docx-builder'
import { floatBox, floatParts, floatPicture, type Anchor } from '../test/floats-fixtures'
import { documentXml } from '../test/shapes-fixtures'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
/** a picture at the right of the page, clear of the text */
const pic = (a: Partial<Anchor> = {}) => floatPicture({ w: 3, h: 2, hRel: 'page', x: 14, vRel: 'paragraph', y: 0, ...a })

async function open(body: string, params: Record<string, string | boolean> = {}) {
  const blob = await bareDocx(body, (await floatParts()) as DocxParts)
  const v = await viewer({ editable: true, onSave: true, ...params }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'f.docx' }), b64)
  await v.ready('docx')
  await v.page.locator('.de-pages .de-float').first().waitFor()
  await v.edit()
  await v.page.waitForTimeout(300)
  return v
}

const FLOATS = '.de-pages .de-float:not(.de-float-mark)'
const floats = (v: Viewer) => v.page.locator(FLOATS).count()
const selected = (v: Viewer) => v.page.locator('.de-img-sel').count()

/** the paragraphs' texts, without what floats hold */
const texts = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-body [data-pa]')].map((el) => {
      const c = el.cloneNode(true) as HTMLElement
      c.querySelectorAll('.de-float').forEach((f) => f.replaceChildren())
      return c.textContent!.replace(/\u200b/g, '')
    }),
  )

/** the caret: its paragraph, and how much of its text is before it */
const caret = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const node = s.focusNode!
    const el = (node.nodeType === 1 ? (node as Element) : node.parentElement!).closest<HTMLElement>('[data-pa]')
    if (!el) return 'none'
    const r = document.createRange()
    r.setStart(el, 0)
    r.setEnd(node, s.focusOffset)
    const c = r.cloneContents()
    c.querySelectorAll('.de-float').forEach((f) => f.replaceChildren())
    return `${el.dataset.pa}:${c.textContent!.replace(/\u200b/g, '').length}`
  })

/** puts the caret at `o` of the text of paragraph `pa` */
async function at(v: Viewer, pa: number, o: number) {
  await v.page.evaluate(
    ([pa, o]) => {
      const el = document.querySelector<HTMLElement>(`.de-pages [data-pa="${pa}"]`)!
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      let left = o!
      let last: Text | null = null
      for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
        if (n.parentElement!.closest('.de-float') || n.data === '\u200b') continue
        last = n
        if (left <= n.length) break
        left -= n.length
      }
      el.closest<HTMLElement>('[contenteditable=true]')!.focus()
      getSelection()!.collapse(last ?? el, last ? Math.min(left, last.length) : 0)
    },
    [pa, o] as const,
  )
  await v.page.waitForTimeout(100)
}

/** puts the caret at the end of paragraph `pa`, after what stands there */
async function atEnd(v: Viewer, pa: number) {
  await at(v, pa, 0)
  await v.page.evaluate((pa) => {
    const el = document.querySelector<HTMLElement>(`.de-pages [data-pa="${pa}"]`)!
    getSelection()!.collapse(el, el.childNodes.length)
  }, pa)
  await v.page.waitForTimeout(100)
}

async function press(v: Viewer, key: string) {
  await v.page.keyboard.press(key)
  await v.page.waitForTimeout(120)
}

const undo = (v: Viewer) => press(v, process.platform === 'darwin' ? 'Meta+z' : 'Control+z')

describe('the character of a float in the text', () => {
  test('the arrows pass over it: every press moves the caret', async () => {
    // (float in the middle of a text, at its start, at its end, and alone in a paragraph)
    const v = await open(p(run('ab'), pic(), run('cd')) + p(pic({ y: 3 }), run('ef')) + p(run('gh'), pic({ y: 3 })) + p(pic({ y: 4 })) + p(run('ij')))
    expect(await floats(v)).toBe(4)
    await at(v, 0, 0)
    const right = [await caret(v)]
    for (let i = 0; i < 14; i++) {
      await press(v, 'ArrowRight')
      right.push(await caret(v))
    }
    expect(right).toEqual(['0:0', '0:1', '0:2', '0:3', '0:4', '1:0', '1:1', '1:2', '2:0', '2:1', '2:2', '3:0', '4:0', '4:1', '4:2'])
    const left = [await caret(v)]
    for (let i = 0; i < 14; i++) {
      await press(v, 'ArrowLeft')
      left.push(await caret(v))
    }
    expect(left).toEqual([...right].reverse())
    // down and up, a line at a time; Home and End
    await at(v, 0, 0)
    const down = [await caret(v)]
    for (let i = 0; i < 4; i++) {
      await press(v, 'ArrowDown')
      down.push((await caret(v)).split(':')[0])
    }
    expect(down).toEqual(['0:0', '1', '2', '3', '4'])
    for (let i = 3; i >= 0; i--) {
      await press(v, 'ArrowUp')
      expect((await caret(v)).split(':')[0]).toBe(`${i}`)
    }
    await at(v, 2, 0)
    // (on a Mac the keys of the line are those with Command)
    const [home, end] = process.platform === 'darwin' ? ['Meta+ArrowLeft', 'Meta+ArrowRight'] : ['Home', 'End']
    await press(v, end)
    expect(await caret(v)).toBe('2:2')
    await press(v, home)
    expect(await caret(v)).toBe('2:0')
    expect(v.errors).toEqual([])
  })

  test('typing beside it goes where the caret is, and the float stays', async () => {
    const v = await open(p(run('ab'), pic(), run('cd')) + p(pic({ y: 3 })) + p(run('gh'), pic({ y: 3 })))
    await at(v, 0, 2)
    await v.page.keyboard.type('x')
    await at(v, 1, 0)
    await v.page.keyboard.type('y')
    await at(v, 2, 2)
    await press(v, 'End')
    await v.page.keyboard.type('z')
    await v.page.waitForTimeout(200)
    expect(await texts(v)).toEqual(['abxcd', 'y', 'ghz'])
    expect(await floats(v)).toBe(3)
    expect(v.errors).toEqual([])
  })

  test('Backspace after it selects it, a second one deletes it, and each undo is one step', async () => {
    const v = await open(p(run('abcd ef'), pic(), run('gh')) + p(run('end')))
    await at(v, 0, 7)
    // Delete before it selects it
    await press(v, 'Delete')
    expect(await selected(v)).toBe(1)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['abcd efgh', 'end'])
    await press(v, 'Delete')
    expect(await floats(v)).toBe(0)
    expect(await texts(v)).toEqual(['abcd efgh', 'end'])
    await undo(v)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['abcd efgh', 'end'])
    expect(v.errors).toEqual([])
  })

  test('Backspace against it selects it before it deletes it', async () => {
    const v = await open(p(run('ab'), pic()) + p(run('end')))
    // the caret after the float: at the end of the paragraph
    await atEnd(v, 0)
    await press(v, 'Backspace')
    expect(await selected(v)).toBe(1)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['ab', 'end'])
    await press(v, 'Backspace')
    expect(await floats(v)).toBe(0)
    await undo(v)
    expect(await floats(v)).toBe(1)
    await press(v, 'Backspace')
    expect(v.errors).toEqual([])
  })

  test('a word deleted ends at it, typing does not replace a float Backspace selected', async () => {
    const v = await open(p(run('one two'), pic(), run('three')) + p(run('end')))
    await at(v, 0, 12)
    await press(v, process.platform === 'darwin' ? 'Alt+Backspace' : 'Control+Backspace')
    expect(await texts(v)).toEqual(['one two', 'end'])
    expect(await floats(v)).toBe(1)
    // (the caret is after the float now)
    await press(v, 'Backspace')
    expect(await selected(v)).toBe(1)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['one two!', 'end'])
    expect(v.errors).toEqual([])
  })

  test('a range that holds it deletes it, and it is cut and pasted with its text', async () => {
    const v = await open(p(run('ab'), pic(), run('cd')) + p(run('end')))
    await at(v, 0, 1)
    await press(v, 'Shift+ArrowRight')
    await press(v, 'Shift+ArrowRight')
    const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await press(v, `${mod}+x`)
    expect(await floats(v)).toBe(0)
    expect(await texts(v)).toEqual(['ad', 'end'])
    await at(v, 1, 3)
    await press(v, `${mod}+v`)
    await v.page.waitForTimeout(400)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['ad', 'endbc'])
    await undo(v)
    expect(await floats(v)).toBe(0)
    await undo(v)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['abcd', 'end'])
    expect(v.errors).toEqual([])
  })

  test('with Suggesting on it is selected, then deleted as a picture in the line is: pictures are not tracked', async () => {
    const v = await open(p(run('ab'), pic()) + p(run('end')))
    await v.btn('Track changes').click()
    await atEnd(v, 0)
    await press(v, 'Backspace')
    expect(await selected(v)).toBe(1)
    expect(await floats(v)).toBe(1)
    await press(v, 'Backspace')
    expect(await floats(v)).toBe(0)
    await undo(v)
    expect(await floats(v)).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('an input method composing beside it loses nothing', async () => {
    const v = await open(p(run('ab'), pic()) + p(pic({ y: 3 })) + p(run('end')))
    const cdp = await v.ctx.newCDPSession(v.page)
    const compose = async (steps: string[], done: string) => {
      for (const s of steps) await cdp.send('Input.imeSetComposition', { text: s, selectionStart: s.length, selectionEnd: s.length })
      await cdp.send('Input.insertText', { text: done })
      await v.page.waitForTimeout(400)
    }
    await at(v, 0, 2)
    await press(v, 'End')
    await compose(['n', 'ni'], '你')
    await at(v, 1, 0)
    await compose(['h', 'ha'], '好')
    expect(await texts(v)).toEqual(['ab你', '好', 'end'])
    expect(await floats(v)).toBe(2)
    expect(v.errors).toEqual([])
  })
})

describe('a click on a float', () => {
  const middle = async (v: Viewer, i = 0) => {
    const r = (await v.page.locator(FLOATS).nth(i).boundingBox())!
    return { x: r.x + r.width / 2, y: r.y + r.height / 2 }
  }

  test('one in front is selected, also over text; one behind where no text lies over it', async () => {
    const long = 'words of a line that is long enough to go under the pictures of this page '.repeat(3)
    const v = await open(
      p(run(long)) +
        p(pic({ hRel: 'column', x: 1, y: -1 }), pic({ behind: true, y: 5 }), floatBox({ w: 3, h: 2, hRel: 'page', x: 2, vRel: 'page', y: 12, behind: true }, ['boxed'])) +
        p(pic({ behind: true, hRel: 'column', x: 9, y: -2 })) +
        p(run(long)),
    )
    // in front, over the text
    const front = await middle(v)
    await v.page.mouse.click(front.x, front.y)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(1)
    expect(await v.page.locator('.de-img-h').count()).toBe(8)
    // behind, on the empty part of the page
    for (const i of [1, 2]) {
      await at(v, 3, 0)
      expect(await selected(v)).toBe(0)
      const free = await middle(v, i)
      await v.page.mouse.click(free.x, free.y)
      await v.page.waitForTimeout(200)
      expect(await selected(v)).toBe(1)
      // (a text box has a frame and no handles)
      expect(await v.page.locator('.de-img-h').count()).toBe(i === 1 ? 8 : 0)
    }
    // behind the text: the click is for the text
    const over = (await v.page.locator(FLOATS).nth(3).boundingBox())!
    // a place where a line of the first paragraph lies on the picture
    const under = await v.page.evaluate((f) => {
      const r = document.createRange()
      r.selectNodeContents(document.querySelector('.de-pages [data-pa="0"]')!)
      for (const l of r.getClientRects()) {
        const [x, y] = [f.x + f.width / 2, l.y + l.height / 2]
        if (l.x < x && l.right > x && y > f.y && y < f.y + f.height) return { x, y }
      }
      return null!
    }, over)
    await at(v, 1, 0)
    await v.page.mouse.click(under.x, under.y)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('its handles resize it from where it is drawn; Delete deletes it', async () => {
    const v = await open(p(run('text '), pic({ hRel: 'column', x: 2, y: 2 })) + p(run('end')))
    const c = await middle(v)
    await v.page.mouse.click(c.x, c.y)
    await v.page.waitForTimeout(200)
    const before = (await v.page.locator(FLOATS).boundingBox())!
    const frame = (await v.page.locator('.de-img-sel').boundingBox())!
    expect(Math.abs(frame.x - before.x) + Math.abs(frame.y - before.y)).toBeLessThan(4)
    const handle = (await v.page.locator('.de-img-se').boundingBox())!
    await v.page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(handle.x + 80, handle.y + 60, { steps: 5 })
    const during = (await v.page.locator('.de-img-sel').boundingBox())!
    const img = (await v.page.locator(`${FLOATS} img`).boundingBox())!
    expect(Math.abs(during.x - frame.x) + Math.abs(during.y - frame.y)).toBeLessThan(1)
    expect(Math.abs(img.x - before.x) + Math.abs(img.y - before.y)).toBeLessThan(1)
    await v.page.mouse.up()
    await v.page.waitForTimeout(500)
    const after = (await v.page.locator(FLOATS).boundingBox())!
    expect(after.width).toBeGreaterThan(before.width + 40)
    expect(Math.abs(after.x - before.x) + Math.abs(after.y - before.y)).toBeLessThan(1)
    const now = (await v.page.locator('.de-img-sel').boundingBox())!
    expect(Math.abs(now.width - after.width)).toBeLessThan(4)
    await press(v, 'Delete')
    expect(await floats(v)).toBe(0)
    await undo(v)
    expect(await floats(v)).toBe(1)
    expect(v.errors).toEqual([])
  })
})

describe('a float on paper and in a web page', () => {
  test('is where the page on screen has it', async () => {
    const v = await open(p(run('one')) + p(run('two '), pic({ hRel: 'margin', x: 4, y: 3 }), pic({ hRel: 'page', x: 2, vRel: 'page', y: 20, behind: true })) + p(run('three')))
    const boxes = (root: string) =>
      `[...document.querySelectorAll('${root} .de-float img')].map((i) => { const r = i.getBoundingClientRect(); const p = i.closest('.de-page-inner').getBoundingClientRect(); const z = p.width / i.closest('.de-page-inner').offsetWidth; return [Math.round((r.left - p.left) / z), Math.round((r.top - p.top) / z), Math.round(r.width / z)] })`
    const screen = (await v.page.evaluate(boxes('.de-pages'))) as number[][]
    expect(screen.length).toBe(2)
    const { text } = await v.downloadAs('Web page')
    const web = await v.ctx.newPage()
    await web.setContent(text)
    await web.waitForTimeout(300)
    const there = (await web.evaluate(boxes('body'))) as number[][]
    for (let i = 0; i < 2; i++) for (let k = 0; k < 3; k++) expect(Math.abs(there[i][k] - screen[i][k])).toBeLessThanOrEqual(2)
    await v.page.evaluate((b) => {
      const made = new MutationObserver((list) => {
        for (const m of list) for (const n of m.addedNodes) if (n instanceof HTMLIFrameElement) {
          const w = n.contentWindow as any
          w.document.execCommand = () => false
          w.print = () => ((window as any).__printed = w.eval(b))
        }
      })
      made.observe(document.body, { childList: true })
    }, boxes('body'))
    await v.menu(/^Print/)
    await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
    const printed = (await v.page.evaluate(() => (window as any).__printed)) as number[][]
    for (let i = 0; i < 2; i++) for (let k = 0; k < 3; k++) expect(Math.abs(printed[i][k] - screen[i][k])).toBeLessThanOrEqual(2)
    expect(v.errors).toEqual([])
  })
})

describe('a saved file', () => {
  test('keeps the anchor when the text beside its character is edited', async () => {
    const v = await open(p(run('ab'), pic(), run('cd')) + p(run('end')))
    await at(v, 0, 0)
    await v.page.keyboard.type('x')
    await v.page.waitForTimeout(200)
    const saved = await v.save()
    const xml = await documentXml(new Blob([saved.bytes]))
    expect(xml).toContain('<wp:anchor')
    expect(xml).toContain('relativeFrom="page"')
  })
})


