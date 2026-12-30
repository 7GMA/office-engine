// OpenDocument drawings in text: turned frames, shapes and groups, and the objects (charts) a frame holds.
import { describe, expect, test } from 'bun:test'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { convertOdfZip } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { odtFile, PNG } from './odt-builder'

async function open(file: Blob, name: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(file, { name })
  await engine.call('docx.start', [])
  const done = events.find((e) => e.event === 'docx:done')?.data
  if (done?.error) throw new Error(done.error)
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const runs: Inline[] = blocks.filter((b): b is Paragraph => b.t === 'p').flatMap((p) => p.runs)
  return { engine, runs }
}

const convertedXml = async (file: Blob, part = 'word/document.xml') => {
  const converted = await convertOdfZip(await ZipArchive.open(new BlobSource(file)))
  const zip = await ZipArchive.open(new BlobSource(converted!.file))
  return zip.text(part)
}

const image = '<draw:image xlink:href="Pictures/dot.png"/>'
const files = { 'Pictures/dot.png': PNG }
const inch = 914400

describe('odt: turned frames (#1167)', () => {
  // as LibreOffice writes a turned frame: no svg:x, the place in the transform (radians, counterclockwise, about the origin)
  const turned = (inner: string, anchor = 'paragraph', name = 'draw:frame') =>
    `<${name} text:anchor-type="${anchor}" svg:width="2in" svg:height="1in" draw:transform="rotate (${Math.PI / 6}) translate(3in 2in)">${inner}</${name}>`
  // the middle of the box turned 30 degrees counterclockwise about the origin, then moved
  const [c, s] = [Math.cos(Math.PI / 6), Math.sin(Math.PI / 6)]
  const cx = 1 * c + 0.5 * s + 3
  const cy = -1 * s + 0.5 * c + 2

  for (const [what, frame] of [
    ['a picture', turned(image)],
    ['a text box', turned('<draw:text-box><text:p>box</text:p></draw:text-box>')],
    ['a shape', turned('<draw:enhanced-geometry draw:type="rectangle"/><text:p>shape</text:p>', 'paragraph', 'draw:custom-shape')],
    ['a picture anchored to a character', turned(image, 'char')],
    ['a picture anchored to the page', turned(image, 'page')],
  ]) {
    test(`${what} keeps its angle and its place`, async () => {
      const xml = await convertedXml(await odtFile({ body: `<text:p>a${frame}</text:p>`, files }))
      expect(xml).toContain('<a:xfrm rot="19800000">')
      const at = [...xml.matchAll(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/g)].map((m) => Number(m[1]))
      expect(Math.abs(at[0] - (cx - 1) * inch)).toBeLessThan(20)
      expect(Math.abs(at[1] - (cy - 0.5) * inch)).toBeLessThan(20)
      // the room the turned frame takes beyond its own box
      expect(Number(/<wp:effectExtent l="(\d+)" t="(\d+)"/.exec(xml)![2])).toBeGreaterThan(0.4 * inch)
    })
  }

  test('one in its line is turned too, and the view draws it so', async () => {
    const file = await odtFile({ body: `<text:p>a${turned(image, 'as-char')}</text:p>`, files })
    const { runs } = await open(file, 'turned.odt')
    const img = runs.find((r) => r.t === 'img')!
    expect(img.t === 'img' && img.look?.rot).toBe(330)
  })

  test('the shapes of an anchored group float where the group has them', async () => {
    const shape = (x: number) => `<draw:rect svg:x="${x}in" svg:y="1in" svg:width="1in" svg:height="1in"><text:p>r</text:p></draw:rect>`
    const xml = await convertedXml(await odtFile({ body: `<text:p>a<draw:g text:anchor-type="paragraph" draw:z-index="3">${shape(1)}<draw:g>${shape(4)}</draw:g></draw:g></text:p>` }))
    expect(xml).not.toContain('<wp:inline')
    expect([...xml.matchAll(/<wp:positionH relativeFrom="column"><wp:posOffset>(\d+)/g)].map((m) => Number(m[1]))).toEqual([inch, 4 * inch])
  })

  test('a hostile transform neither throws nor hangs', async () => {
    const frame = (t: string) => `<draw:frame svg:width="1in" svg:height="1in" draw:transform="${t}">${image}</draw:frame>`
    const bad = ['a'.repeat(1 << 20), `rotate${' '.repeat(1 << 20)}`, `translate(${' '.repeat(1 << 20)}1cm x`, 'scale(1e308) scale(1e308) translate(1e308cm 1e308in)', 'matrix(1e308 1e308 1e308 1e308 1cm 1cm) rotate(1e308)', 'rotate(x) skewX(NaN) '.repeat(5000)]
    const xml = await convertedXml(await odtFile({ body: `<text:p>${bad.map(frame).join('')}</text:p>`, files }))
    expect(xml.match(/<w:drawing>/g)!.length).toBe(bad.length)
    expect(xml).not.toMatch(/NaN|Infinity|e\+/)
  }, 10000)
})

