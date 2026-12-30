/** What a slide's file says of lines, shadows and fills, looked at in the pixels of the page */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const xfrm = (x: number, y: number, w: number, h: number, attrs = '') => `<a:xfrm${attrs}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
const solid = (c: string) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`
const sp = (id: number, spPr: string, more = '', attrs = '') => `<p:sp${attrs}><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr>${more}</p:sp>`
const prst = (name: string, av = '') => `<a:prstGeom prst="${name}"><a:avLst>${av}</a:avLst></a:prstGeom>`
const ln = (w: number, inner: string, attrs = '') => `<a:ln w="${emu(w)}"${attrs}>${solid('000000')}${inner}</a:ln>`

/** the sample's first slide with only these shapes, served to the page as a file of its own */
async function open(tree: string, edit?: (z: Record<string, Uint8Array>, xml: string) => string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  let xml = strFromU8(z['ppt/slides/slide1.xml'])
  xml = xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>'))
  z['ppt/slides/slide1.xml'] = strToU8(edit ? edit(z, xml) : xml)
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/drawing.pptx' }, { setup: (v) => v.page.route('**/gen/drawing.pptx', (r) => r.fulfill({ body: file })) })
  return v
}

/** the slide as pixels: `at(x, y)`, the color at a point of the slide, in the slide's px */
async function pixels(v: Awaited<ReturnType<typeof open>>) {
  const slide = v.page.locator('.de-slide-frame .de-slide').first()
  await slide.waitFor()
  await v.page.waitForFunction(() => !document.querySelector('[data-de-painting]'))
  const box = (await slide.boundingBox())!
  const wide = await slide.evaluate((el) => parseFloat((el.firstElementChild as HTMLElement).style.width))
  const png = await decodePng(new Uint8Array(await slide.screenshot()))
  const k = png.w / wide
  expect(box.width).toBeGreaterThan(100)
  return (x: number, y: number) => {
    const i = (Math.round(y * k) * png.w + Math.round(x * k)) * png.channels
    return [png.color[i], png.color[i + 1], png.color[i + 2]]
  }
}
const dark = (p: number[]) => p[0] + p[1] + p[2] < 200
const white = (p: number[]) => p[0] + p[1] + p[2] > 700

describe('lines of a slide', () => {
  test('a custom dash leaves its gaps, a pointed corner reaches past a round one, an arrow ends in a point', async () => {
    const line = (id: number, y: number, inner: string, attrs = '') => sp(id, xfrm(100, y, 400, 0) + prst('line') + ln(20, inner, attrs))
    // (80 px on, 60 off; then an arrow whose tip is at x = 500; then two triangles with their tops at y = 300)
    const tree =
      line(2, 100, '<a:custDash><a:ds d="400000" sp="300000"/></a:custDash>') +
      line(3, 200, '<a:tailEnd type="triangle"/>') +
      sp(4, xfrm(100, 300, 160, 140) + prst('triangle') + ln(20, '<a:miter lim="800000"/>')) +
      sp(5, xfrm(400, 300, 160, 140) + prst('triangle') + ln(20, '<a:round/>'))
    const v = await open(tree)
    const at = await pixels(v)
    expect(dark(at(140, 100))).toBe(true)
    expect(white(at(210, 100))).toBe(true)
    expect(dark(at(260, 100))).toBe(true)
    // beside the tip, where a line run to the end would show on both sides of the point
    expect(white(at(497, 193))).toBe(true)
    expect(white(at(497, 207))).toBe(true)
    expect(dark(at(480, 200))).toBe(true)
    // above the top of a triangle: the miter's point is 20 px out, the round corner 10
    expect(dark(at(180, 284))).toBe(true)
    expect(white(at(480, 284))).toBe(true)
    expect(v.errors).toEqual([])
  })
})
