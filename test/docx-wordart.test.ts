/** WordArt and text watermarks (#322): what is read of the file, and how the PDF draws them. The view: e2e/docx-wordart.spec.ts. */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem } from '../src/core/draw/types'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { Inline } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { testFont } from './font-builder'

const TYPE = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136"><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
const art = (attrs: string, path: string, inner = '', style = '') => `<v:shape type="#_x0000_t136" style="width:300pt;height:75pt;${style}" ${attrs}>${inner}<v:textpath ${path}/></v:shape>`
const pict = (inner: string) => `<w:p><w:r><w:pict>${inner}</w:pict></w:r></w:p>`

async function open(body: string) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body))))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}
type Shape = Extract<Inline, { t: 'shape' }>
async function read(inner: string): Promise<Shape> {
  const { blocks } = await open(pict(inner))
  const p = blocks[0]
  return (p.t === 'p' ? p.runs[0] : undefined) as Shape
}

describe('WordArt read from the file', () => {
  test("Word's own watermark, with the shape type it writes before the shape", async () => {
    const x = await read(TYPE + art('fillcolor="silver" stroked="f"', 'style="font-family:&quot;Calibri&quot;;font-size:1pt;font-weight:bold;font-style:italic" string="DRAFT"', '<v:fill opacity=".5"/>', 'position:absolute;rotation:315;z-index:-1'))
    expect([x.w, x.h, x.fl?.behind]).toEqual([300, 75, true])
    expect(x.wm).toEqual({ text: 'DRAFT', font: expect.stringContaining('Calibri'), b: true, i: true, color: '#c0c0c0', opacity: 0.5, rot: 315 })
  })

  test('opacity in each way it is written, turns in 65536ths, an outline, lines', async () => {
    const opacity = async (v: string) => (await read(art('', 'string="A"', `<v:fill opacity="${v}"/>`))).wm!.opacity
    expect(await Promise.all(['32768f', '25%', '0', '2', 'x'].map(opacity))).toEqual([0.5, 0.25, 0, 1, undefined])
    expect((await read(art('', 'string="A"', '', 'rotation:-2949120fd'))).wm!.rot).toBe(-45)
    expect((await read(art('filled="f" strokecolor="red" fillcolor="blue"', 'string="A"'))).wm!.color).toBe('#ff0000')
    expect((await read(art('', 'string="A&#13;&#10;B"'))).wm!.text).toBe('A\nB')
  })

  test('a shape beside a shape type of WordArt is a shape', async () => {
    const x = await read(`${TYPE}<v:oval style="width:100pt;height:40pt" fillcolor="#00b050"/>`)
    expect(x.wm).toBeUndefined()
    expect(x.diagram?.els).toHaveLength(1)
  })
})

describe('WordArt in the PDF', () => {
  const groups = async (path: string) => {
    const [page] = await docxPages(await open(pict(art('fillcolor="silver"', `style="font-family:&quot;Test Em&quot;" ${path}`, '<v:fill opacity=".5"/>'))), {
      fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 1000, space: 500 }) }]), part: async () => null, onWarning: () => {},
    })
    const all = (items: DrawItem[]): Extract<DrawItem, { t: 'group' }>[] => items.flatMap((i) => (i.t === 'group' ? [i, ...all(i.items)] : []))
    return all(page.items).filter((g) => g.opacity === 0.5)
  }
  test('is as wide and as high as its shape', async () => {
    const [g] = await groups('string="DRAFT"')
    const [a, b, c, d] = g.transform!
    // (500 px wide and 110 high at its size: 400 × 100 px)
    expect([a * 500, b, c, d * 110].map((v) => Math.round(v * 100) / 100)).toEqual([400, 0, 0, 100])
  })
  test('its lines share the height', async () => {
    const [one, two] = await groups('string="DRAFT&#10;AB"')
    expect(one.transform![3] * 110).toBeCloseTo(50)
    expect(two.transform![0] * 200).toBeCloseTo(400)
    expect(two.transform![5] - one.transform![5]).toBeCloseTo(50)
  })
})
