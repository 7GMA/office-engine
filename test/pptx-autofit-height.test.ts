/** a shape that grows to its text (`spAutoFit`) gets the size the text takes, said with the edit of the text (#381) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { TextSize } from '../src/core/pptx/fit'
import type { Box, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const PX = 9525
interface Spec {
  id?: number
  xywh?: number[]
  xfrm?: string
  body?: string
  fit?: string
  algn?: string
  geom?: string
}
const xf = ([x, y, w, h]: number[], attrs = '') => `<a:xfrm${attrs}><a:off x="${x * PX}" y="${y * PX}"/><a:ext cx="${w * PX}" cy="${h * PX}"/></a:xfrm>`
const box = ({ id = 900, xywh = [100, 100, 200, 60], xfrm = '', body = '', fit = '<a:spAutoFit/>', algn = 'l', geom = 'rect' }: Spec = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xf(xywh, xfrm)}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr${body}>${fit}</a:bodyPr><a:lstStyle/><a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US"/><a:t>one</a:t></a:r></a:p></p:txBody></p:sp>`
const group = (id: number, at: number[], ch: number[], inner: string, attrs = '') =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xf(at, attrs).replace('</a:xfrm>', `<a:chOff x="${ch[0] * PX}" y="${ch[1] * PX}"/><a:chExt cx="${ch[2] * PX}" cy="${ch[3] * PX}"/></a:xfrm>`)}</p:grpSpPr>${inner}</p:grpSp>`

function deck(shapes: string) {
  const z = { ...SAMPLE }
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shapes + '</p:spTree>'))
  return new Blob([zipSync(z) as Uint8Array<ArrayBuffer>])
}
const open = async (shapes: string) => {
  const e = new Engine(() => undefined)
  await e.open(deck(shapes), {})
  return e
}
const boxOf = (m: SlideModel, sid = 900) => m.els.find((e) => e.t === 'shape' && e.sid === sid)!.box
const TEXT = [{ k: 0, runs: [{ text: 'two' }] }]
const type = async (e: Engine, size?: TextSize, sid = 900, text = TEXT) => (await e.call('pptx.setText', [0, sid, text, undefined, true, size])) as SlideModel
const read = async (e: Engine) => (await e.call('pptx.slide', [0])) as SlideModel
const round = (b: Box) => [b.x, b.y, b.w, b.h].map((v) => Math.round(v * 100) / 100)

/** a point of a box, given as a share of its sides, where it is on the slide */
const point = (b: Box, fx: number, fy: number) => {
  const a = ((b.rot ?? 0) * Math.PI) / 180
  const [dx, dy] = [(fx - 0.5) * b.w, (fy - 0.5) * b.h]
  return [b.x + b.w / 2 + dx * Math.cos(a) - dy * Math.sin(a), b.y + b.h / 2 + dx * Math.sin(a) + dy * Math.cos(a)]
}
const near = (a: number[], b: number[], by = 0.01) => a.forEach((v, i) => expect(Math.abs(v - b[i])).toBeLessThan(by))

describe('the box of the text', () => {
  test('grows and shrinks from the side its text is anchored to', async () => {
    for (const [body, want] of [['', [100, 100, 200, 150]], [' anchor="ctr"', [100, 55, 200, 150]], [' anchor="b"', [100, 10, 200, 150]]] as const) {
      const e = await open(box({ body }))
      expect(round(boxOf(await type(e, { h: 150 })))).toEqual([...want])
      expect(boxOf(await type(e, { h: 60 }))).toEqual({ x: 100, y: 100, w: 200, h: 60 })
    }
  })

  test('turned: the anchored side stays where it is on the slide', async () => {
    for (const [body, fy] of [['', 0], [' anchor="ctr"', 0.5], [' anchor="b"', 1]] as const) {
      const e = await open(box({ body, xfrm: ' rot="2700000" flipV="1"' }))
      const was = boxOf(await read(e))
      const now = boxOf(await type(e, { h: 150 }))
      expect(now).toMatchObject({ rot: 45, flipV: true })
      // (flipped vertically the text is upside down: it is anchored to the opposite side)
      near([now.h, ...point(now, 0, 1 - fy), ...point(now, 1, 1 - fy)], [150, ...point(was, 0, 1 - fy), ...point(was, 1, 1 - fy)])
    }
  })

  test('with lines that do not wrap: its width too, from the side they are aligned to', async () => {
    for (const [algn, body, x] of [['l', '', 100], ['ctr', '', 50], ['r', '', 0], ['l', ' anchorCtr="1"', 50]] as const) {
      const e = await open(box({ algn, body: ` wrap="none"${body}` }))
      expect(round(boxOf(await type(e, { w: 300, h: 80 })))).toEqual([x, 100, 300, 80])
    }
    const wraps = await open(box())
    expect(round(boxOf(await type(wraps, { w: 300, h: 80 })))).toEqual([100, 100, 200, 80])
  })

  test('of a shape Office keeps the text inside of: the height that gives the text its room', async () => {
    // (the text of an ellipse has 1 / √2 of its sides, that of a diamond the half)
    for (const [geom, share] of [['ellipse', Math.SQRT1_2], ['diamond', 0.5]] as const) {
      const e = await open(box({ geom }))
      expect(Math.abs(boxOf(await type(e, { h: 100 })).h - 100 / share)).toBeLessThan(0.2)
      expect(Math.abs(boxOf(await type(e, { h: 60 })).h - 60 / share)).toBeLessThan(0.2)
    }
    // a letter typed in one PowerPoint has sized: the height is that of the same lines
    const e = await open(box({ geom: 'ellipse', xywh: [100, 100, 200, 60 * Math.SQRT2] }))
    expect(boxOf(await type(e, { h: 60 })).h).toBeCloseTo(60 * Math.SQRT2, 1)
    // rounded corners take a little of each side: such a box gets smaller too
    const r = await open(box({ geom: 'roundRect', xywh: [100, 100, 200, 180] }))
    const { h } = boxOf(await type(r, { h: 60 }))
    expect(h).toBeGreaterThan(64)
    expect(h).toBeLessThan(70)
  })

  test('is left alone where it does not grow to its text, for vertical text, columns, and sizes that are none', async () => {
    for (const spec of [{ fit: '' }, { fit: '<a:noAutofit/>' }, { fit: '<a:normAutofit/>' }, { body: ' vert="vert"' }, { body: ' numCol="2"' }]) {
      expect(round(boxOf(await type(await open(box(spec)), { h: 150 })))).toEqual([100, 100, 200, 60])
    }
    for (const size of [{ h: NaN }, { h: -5 }, { h: Infinity }, { h: '9' }, {}, 7, { h: 60.3 }]) {
      expect(round(boxOf(await type(await open(box()), size as TextSize)))).toEqual([100, 100, 200, 60])
    }
  })

  test('is one step of Undo with the text, and is saved', async () => {
    const e = await open(box())
    await type(e, { h: 150 })
    const saved = (await e.call('save', [])) as Blob
    const xml = strFromU8(unzipSync(new Uint8Array(await saved.arrayBuffer()))['ppt/slides/slide1.xml'])
    expect(xml).toContain(`<a:off x="${100 * PX}" y="${100 * PX}"/><a:ext cx="${200 * PX}" cy="${150 * PX}"/>`)
    const words = (m: SlideModel) => JSON.stringify(m.els.find((x) => x.t === 'shape' && x.sid === 900))
    const undone = ((await e.call('pptx.undo', [])) as { model: SlideModel }).model
    expect([boxOf(undone).h, words(undone).includes('"one"')]).toEqual([60, true])
    const redone = ((await e.call('pptx.undo', [true])) as { model: SlideModel }).model
    expect([boxOf(redone).h, words(redone).includes('"two"')]).toEqual([150, true])
  })

  test('of a placeholder that has its place from the layout: it gets one of its own', async () => {
    const e = await open('')
    await e.call('pptx.slides', [{ op: 'add', after: 0, layout: 'content' }])
    const read = async () => (await e.call('pptx.slide', [1])) as SlideModel
    const ph = (await read()).els.find((x) => x.t === 'shape' && x.text?.ph) as Extract<SlideModel['els'][number], { t: 'shape' }>
    const pres = (e as unknown as { pptx: { pkg: { text(p: string): Promise<string>; setPart(p: string, t: string): void }; meta: { slides: { path: string }[] } } }).pptx
    const path = pres.meta.slides[1].path
    const own = new RegExp(`(id="${ph.sid}"[\\s\\S]*?<p:spPr)[\\s\\S]*?(<p:txBody>\\s*<a:bodyPr)[^>]*?(?:/>|>[\\s\\S]*?</a:bodyPr>)`)
    const xml = await pres.pkg.text(path)
    expect(xml).toMatch(own)
    pres.pkg.setPart(path, xml.replace(own, '$1/>$2><a:spAutoFit/></a:bodyPr>'))
    const was = boxOf(await read(), ph.sid)
    const now = boxOf((await e.call('pptx.setText', [1, ph.sid!, [{ runs: [{ text: 'two' }] }], undefined, true, { h: was.h + 40 }])) as SlideModel, ph.sid)
    expect([now.w, Math.round(now.h - was.h), now.x]).toEqual([was.w, 40, was.x])
  })
})

/** how far the box goes over the frame of the group 950, seen in the group's own directions */
const over = (m: SlideModel) => {
  const g = m.groups![950]
  const t = (-(g.rot ?? 0) * Math.PI) / 180
  return Math.max(0, ...[[0, 0], [1, 0], [0, 1], [1, 1]].flatMap(([fx, fy]) => {
    const [x, y] = point(boxOf(m), fx, fy)
    const [dx, dy] = [x - g.x - g.w / 2, y - g.y - g.h / 2]
    return [Math.abs(dx * Math.cos(t) - dy * Math.sin(t)) - g.w / 2, Math.abs(dx * Math.sin(t) + dy * Math.cos(t)) - g.h / 2]
  }))
}

describe('in a group', () => {
  const other = box({ id: 901, xywh: [100, 100, 50, 60], fit: '' })

  test('scaled: the size is the one on the slide, and the frame of the group goes with it', async () => {
    // (what the group holds is drawn twice as wide and half as high)
    const e = await open(group(950, [40, 40, 400, 30], [100, 100, 200, 60], box() + other))
    const was = await read(e)
    expect(round(boxOf(was))).toEqual([40, 40, 400, 30])
    const now = await type(e, { h: 90 })
    expect(round(boxOf(now))).toEqual([40, 40, 400, 90])
    expect(round(now.groups![950])).toEqual([40, 40, 400, 90])
    expect(boxOf(now, 901)).toEqual(boxOf(was, 901))
    const back = await type(e, { h: 30 })
    expect(back.groups).toEqual(was.groups)
  })

  test('turned, flipped and in another group: nothing else moves, and each frame holds what is in it', async () => {
    for (const attrs of ['', ' rot="1800000"', ' flipV="1"', ' flipH="1" rot="5400000"', ' flipH="1" flipV="1" rot="4000000"']) {
      for (const [own, body, fy] of [['', '', 0], [' rot="16200000"', ' anchor="b"', 1], [' rot="900000"', ' anchor="ctr"', 0.5]] as const) {
        // (frames that hold what is in them from the start, however it is turned: a square about the middle of each)
        const inner = group(951, [10, 10, 315, 315], [95, 25, 210, 210], box({ xfrm: own, body }) + other, attrs)
        const e = await open(group(950, [200, 150, 448, 448], [-56.5, -56.5, 448, 448], inner, ' rot="1200000"'))
        const was = await read(e)
        const now = await type(e, { h: 260 })
        const [a, b] = [boxOf(was), boxOf(now)]
        const side = a.flipV ? 1 - fy : fy
        near([b.h, b.w, ...point(b, 0, side), ...point(b, 1, side)], [260, a.w, ...point(a, 0, side), ...point(a, 1, side)], 0.02)
        near(round(boxOf(now, 901)), round(boxOf(was, 901)), 0.02)
        expect(over(was)).toBeLessThan(0.1)
        expect(over(now)).toBeLessThan(0.1)
      }
    }
  })
})

test('in a room every copy gives the box the size measured where it was typed; Undo takes both back', async () => {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(deck(box({ body: ' anchor="b"' })), { worker: false })
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 2), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const same = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    expect(await b.client.call('collab.digest')).toBe((await a.client.call('collab.digest'))!)
    return round(boxOf(await b.client.call('pptx.slide', 0)))
  }
  await same()
  await a.client.call('pptx.setText', 0, 900, TEXT, undefined, true, { h: 150 })
  expect(await same()).toEqual([100, 10, 200, 150])
  // (both at once: the box has the size said with the text that stays)
  await Promise.all([a.client.call('pptx.setText', 0, 900, TEXT, undefined, true, { h: 90 }), b.client.call('pptx.setText', 0, 900, TEXT, undefined, true, { h: 120 })])
  expect([90, 120]).toContain((await same())[3])
  await b.client.call('pptx.undo')
  await a.client.call('pptx.undo')
  await a.client.call('pptx.undo')
  expect(await same()).toEqual([100, 100, 200, 60])
  for (const x of [a, b]) {
    x.collab.close()
    x.client.destroy()
  }
})
