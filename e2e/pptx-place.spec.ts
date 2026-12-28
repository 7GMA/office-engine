import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

/** The slide in view, the selected shape, and where a command goes: they are one place (#692, #693, #448, #702). */

useBrowser()

const COUNT = 8
/** eight slides, each with a box of its own */
const file = (() => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const edit = (path: string, from: string, to: string) => (z[path] = strToU8(strFromU8(z[path]).replace(from, to)))
  const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rels = (r: string) => strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r}</Relationships>`)
  for (let n = 1; n <= COUNT; n++) {
    z[`ppt/slides/slide${n}.xml`] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
        `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box ${n}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="3000000" y="2500000"/><a:ext cx="4000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
        `<a:solidFill><a:srgbClr val="CFE2F3"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>Box ${n}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    )
    z[`ppt/slides/_rels/slide${n}.xml.rels`] = rels(`<Relationship Id="rId1" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout7.xml"/>`)
    if (n <= 5) continue
    edit('ppt/_rels/presentation.xml.rels', '</Relationships>', `<Relationship Id="rId9${n}" Type="${REL}/slide" Target="slides/slide${n}.xml"/></Relationships>`)
    edit('ppt/presentation.xml', '</p:sldIdLst>', `<p:sldId id="${300 + n}" r:id="rId9${n}"/></p:sldIdLst>`)
    edit('[Content_Types].xml', '</Types>', `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`)
  }
  return Buffer.from(zipSync(z))
})()

const open = async (params: Record<string, string | boolean> = {}, viewport = { width: 1400, height: 900 }) => {
  const v = await viewer({ src: 'gen/eight.pptx', ...params }, { viewport, setup: (v) => v.page.route('**/gen/eight.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-bar').waitFor()
  await onSlide(v, 1)
  return v
}
const onSlide = async (v: Viewer, n: number) => {
  await v.page
    .waitForFunction((n) => document.querySelector('.de-bar')?.textContent?.includes(`Slide ${n} of `), n, { timeout: 5000 })
    .catch(async () => expect((await v.status()).match(/Slide \d+ of/)?.[0]).toBe(`Slide ${n} of`))
}
const frames = (v: Viewer) => v.page.evaluate(() => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(() => r())))))
/** turns the wheel over the slides until the status says slide `n` */
const wheelTo = async (v: Viewer, n: number) => {
  const box = (await v.page.locator('.de-scroll').first().boundingBox())!
  await v.page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
  for (let i = 0; i < 100 && !(await v.status()).includes(`Slide ${n} of `); i++) {
    await v.page.mouse.wheel(0, 60)
    await frames(v)
  }
  await onSlide(v, n)
}
/** the texts of each slide in the saved file, and how many shapes it has */
const saved = async (v: Viewer) => {
  const { engine, info } = await openFile((await v.save()).bytes)
  const out: { boxes: number; text: string; x: number[] }[] = []
  for (let i = 0; i < info.pptx!.count; i++) {
    const m = (await engine.call('pptx.slide', [i])) as { els: { box?: { x: number } }[] }
    out.push({ boxes: m.els.length, text: JSON.stringify(m.els).match(/Box \d/)?.[0] ?? '', x: m.els.map((e) => Math.round(e.box?.x ?? 0)) })
  }
  return out
}

describe('a shape selected on a slide that was scrolled away (#692)', () => {
  const picked = async () => {
    const v = await open({ editable: true, onSave: true })
    await v.page.locator('.de-slide-frame[data-slide="1"]').getByText('Box 1').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-shape-sel').waitFor()
    await wheelTo(v, 3)
    return v
  }

  test('Delete and the arrows leave it alone', async () => {
    const v = await picked()
    expect(await v.page.locator('.de-shape-sel').count()).toBe(0)
    await v.page.keyboard.press('Delete')
    await v.page.keyboard.press('ArrowRight') // (goes to the next slide, as with nothing selected)
    await onSlide(v, 4)
    await v.pick('Insert', 'Ellipse') // (something to save)
    const s = await saved(v)
    expect(s.map((x) => x.boxes)).toEqual([1, 1, 1, 2, 1, 1, 1, 1])
    expect(s[0]).toEqual({ ...s[1], text: 'Box 1' })
    expect(v.errors).toEqual([])
  })

  test('a new shape goes on the slide in view', async () => {
    const v = await picked()
    await v.pick('Insert', 'Rectangle')
    expect((await saved(v)).map((x) => x.boxes)).toEqual([1, 1, 2, 1, 1, 1, 1, 1])
  })

  test('scrolled back to, it is selected as before', async () => {
    const v = await picked()
    await v.page.mouse.wheel(0, -5000)
    await v.page.locator('.de-shape-sel').waitFor()
    await onSlide(v, 1)
    await v.page.keyboard.press('Delete')
    expect((await saved(v)).map((x) => x.boxes)).toEqual([0, 1, 1, 1, 1, 1, 1, 1])
  })
})

describe('slides of another size: the slide in view stays (#693)', () => {
  const middle = (v: Viewer, n: number) => v.page.evaluate((n) => {
    const s = document.querySelector(`.de-slide-frame[data-slide="${n}"]`)?.getBoundingClientRect()
    const g = document.querySelector('.de-scroll')!.getBoundingClientRect()
    return !!s && s.top < g.bottom - 10 && s.bottom > g.top + 10
  }, n)

  for (const editable of [true, false])
    test(`the window and the zoom, ${editable ? 'in the editor' : 'in the view'}`, async () => {
      const v = await open({ editable })
      for (const n of [4, 6]) {
        await wheelTo(v, n)
        for (const [w, h] of [[1000, 900], [1400, 900], [800, 900], [1400, 600], [1400, 900]]) {
          await v.page.setViewportSize({ width: w, height: h })
          await frames(v)
          await onSlide(v, n)
          expect(await middle(v, n)).toBe(true)
        }
        for (const z of ['Zoom in', 'Zoom in', 'Zoom out', 'Zoom out', 'Zoom out', 'Zoom out']) {
          await v.btn(z).click()
          await frames(v)
          await onSlide(v, n)
          expect(await middle(v, n)).toBe(true)
        }
        await v.btn('Zoom in').click()
        await v.btn('Zoom in').click()
      }
      expect(v.errors).toEqual([])
    })

  test('a slide chosen in the list stays in the view too, also the last one', async () => {
    const v = await open()
    for (const n of [4, 8]) {
      await v.page.locator('.de-thumb').nth(n - 1).click()
      await onSlide(v, n)
      for (const z of ['Zoom in', 'Zoom out', 'Zoom out', 'Zoom out']) {
        await v.btn(z).click()
        await frames(v)
        await onSlide(v, n)
      }
      await v.btn('Zoom in').click()
      await v.btn('Zoom in').click()
    }
    // the wheel goes on from there
    await v.page.mouse.move(700, 450)
    await v.page.mouse.wheel(0, -4000)
    await onSlide(v, 1)
  })

  test('the top of the deck stays at the top', async () => {
    const v = await open()
    await v.btn('Zoom in').click()
    await v.btn('Zoom in').click()
    await v.page.setViewportSize({ width: 900, height: 700 })
    await frames(v)
    expect(await v.page.evaluate(() => document.querySelector('.de-scroll')!.scrollTop)).toBe(0)
  })

  test('the Comments panel: a new comment is on the slide that was in view', async () => {
    const v = await open({ editable: true, me: 'Ann', meId: 'u1' })
    await wheelTo(v, 4)
    await v.page.locator('[data-testid="de-comments-toggle"]').click()
    await v.page.locator('.de-cm-panel').waitFor()
    await onSlide(v, 4)
    await v.page.locator('.de-cm-panel').getByRole('button', { name: 'New comment' }).click()
    await v.page.keyboard.type('here')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-cm-card[data-thread]').waitFor()
    expect(await v.page.locator('.de-cm-card[data-thread] .de-cm-quote').innerText()).toBe('Slide 4')
    expect(v.errors).toEqual([])
  })
})

test('in a window where several slides fit the deck opens at its first slide, and PageDown takes one at a time (#448)', async () => {
  const v = await open({}, { width: 390, height: 844 })
  await onSlide(v, 1)
  await v.page.locator('.de-scroll').first().focus()
  for (const n of [2, 3, 4, 5, 6, 7, 8]) {
    await v.page.keyboard.press('PageDown')
    await onSlide(v, n)
  }
  await v.page.keyboard.press('PageUp')
  await onSlide(v, 7)
})

describe('in a room', () => {
  const PORT = 19_000 + Math.floor(Math.random() * 1000)
  const HTTP = `http://localhost:${PORT}`
  let server: ReturnType<typeof Bun.spawn> | null = null
  beforeAll(async () => {
    server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
    for (let i = 0; i < 100; i++) {
      if (await fetch(HTTP).then((r) => r.ok, () => false)) return
      await Bun.sleep(50)
    }
    throw new Error('collab server did not start')
  })
  afterAll(() => server?.kill())

  test('the shape just inserted or duplicated is the one selected (#702)', async () => {
    await fetch(`${HTTP}/rooms/made/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'eight.pptx' } })
    const v = await viewer({ src: `${HTTP}/rooms/made/file?base=0`, name: 'eight.pptx', collab: `ws://localhost:${PORT}/collab`, room: 'made', user: 'Ann', editable: true })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const tops = () => v.page.evaluate(() => [...document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]')].map((e) => (e as HTMLElement).dataset.top!))
    const count = (n: number) => v.page.waitForFunction((n) => new Set([...document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]')].map((e) => (e as HTMLElement).dataset.top)).size === n, n, { timeout: 10_000 })
    await count(1)
    // each new one stays, so that its number is the largest only by chance; the shape made after it is deleted again
    for (let n = 1; n <= 6; n++) {
      await v.pick('Insert', 'Rectangle')
      await count(n + 1)
      const before = new Set(await tops())
      await v.page.keyboard.press('ControlOrMeta+d')
      await count(n + 2)
      await v.page.keyboard.press('Delete')
      await count(n + 1)
      expect(new Set(await tops())).toEqual(before)
    }
    expect(v.errors).toEqual([])
  })
})
