/** How shapes, pictures and table cells of a slide are painted: what the file says reaches the view and the PDF. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync, zlibSync } from 'fflate'
import { drawingColor, sheetColor } from '../src/core/color'
import { decodePng } from '../src/core/draw/image'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { patternCover, patternSvg } from '../src/core/pattern'
import { parsePath } from '../src/core/draw/path'
import { insidePath, slidePage } from '../src/core/pptx/draw'
import { LINE_GEOMS, pictureOutline, presetNames, shapeParts } from '../src/core/pptx/geometry'
import { pathFill, pictureLevels } from '../src/core/pptx/paint'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { parseTheme } from '../src/core/theme'
import type { XEl } from '../src/core/xml'
import { crc32 } from '../src/core/zipwrite'
import { slidesToText } from '../src/react/file/text'
import { testFont } from './font-builder'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })

const chunk = (type: string, data: Uint8Array) => {
  const out = new Uint8Array(12 + data.length)
  const dv = new DataView(out.buffer)
  dv.setUint32(0, data.length)
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i)
  out.set(data, 8)
  dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)) >>> 0)
  return out
}
/** a 2 × 1 PNG: red, then a half transparent white */
const PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
  ...chunk('IHDR', new Uint8Array([0, 0, 0, 2, 0, 0, 0, 1, 8, 6, 0, 0, 0])),
  ...chunk('IDAT', zlibSync(new Uint8Array([0, 255, 0, 0, 255, 255, 255, 255, 128]))),
  ...chunk('IEND', new Uint8Array(0)),
])
/** a JPEG of nothing but its frame header: what the PDF writer asks of one here */
const JPEG = new Uint8Array([0xff, 0xd8, 0xff, 0xc0, 0, 17, 8, 0, 1, 0, 1, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0, 0xff, 0xd9])

const emu = (px: number) => Math.round(px * 9525)
const xfrm = (x = 0, y = 0, w = 100, h = 100) => `<a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
const nv = (id: number, attrs = '') => `<p:nvSpPr><p:cNvPr id="${id}" name="S${id}"${attrs}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
const prst = (name: string) => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`
const rgb = (hex: string) => `<a:srgbClr val="${hex}"/>`
const solid = (hex: string) => `<a:solidFill>${rgb(hex)}</a:solidFill>`
const patt = (prst: string, fg = '000000', bg = 'FFFFFF') => `<a:pattFill prst="${prst}"><a:fgClr>${rgb(fg)}</a:fgClr><a:bgClr>${rgb(bg)}</a:bgClr></a:pattFill>`
const text = (t: string) => `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></p:txBody>`
const sp = (id: number, spPr: string, extra = '', attrs = '', geom = prst('rect')) => `<p:sp>${nv(id, attrs)}<p:spPr>${xfrm()}${geom}${spPr}</p:spPr>${extra}</p:sp>`
const grp = (id: number, fill: string, inner: string, attrs = '') =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"${attrs}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/><a:chOff x="0" y="0"/><a:chExt cx="${emu(200)}" cy="${emu(100)}"/></a:xfrm>${fill}</p:grpSpPr>${inner}</p:grpSp>`
const pic = (id: number, blip = '', geom = prst('rect'), rid = 'rIdP', attrs = '', extra = '') =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="P${id}"${attrs}/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}">${blip}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm()}${geom}${extra}</p:spPr></p:pic>`

/** the sample deck, its first slide holding only `shapes` */
function deck(shapes: string, parts: Record<string, (xml: string) => string> = {}): Uint8Array {
  const z = { ...SAMPLE }
  const s = 'ppt/slides/slide1.xml'
  z[s] = strToU8(strFromU8(z[s]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${shapes}</p:spTree>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  const image = (id: string, to: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${to}"/>`
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', image('rIdP', 'p.png') + image('rIdJ', 'j.jpg') + '</Relationships>'))
  z['ppt/media/p.png'] = PNG
  z['ppt/media/j.jpg'] = JPEG
  for (const [p, edit] of Object.entries(parts)) z[p] = strToU8(edit(strFromU8(z[p])))
  return zipSync(z)
}

async function open(src: Uint8Array) {
  const warnings: string[] = []
  const engine = new Engine((e, d) => e === 'warning' && warnings.push((d as { text: string }).text))
  await engine.open(new Blob([src as BlobPart]), { name: 'deck.pptx' })
  const slide = (i = 0) => engine.call('pptx.slide', [i]) as Promise<SlideModel>
  const xml = async () => {
    const saved = (await engine.call('save', [])) as { blob?: Blob } | Blob
    const blob = saved instanceof Blob ? saved : saved.blob!
    return strFromU8(unzipSync(new Uint8Array(await blob.arrayBuffer()))['ppt/slides/slide1.xml'])
  }
  const page = async (model?: SlideModel) => {
    const z = unzipSync(src)
    return slidePage(model ?? (await slide()), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (n) => z[n] ?? null, onWarning: (t) => warnings.push(t) })
  }
  return { engine, slide, xml, page, warnings }
}

const own = <T extends SlideEl['t']>(m: SlideModel, top: number, t: T) => m.els.find((e) => e.top === top && e.t === t) as Extract<SlideEl, { t: T }>
const shapes = (m: SlideModel, top: number) => m.els.filter((e) => e.top === top) as Extract<SlideEl, { t: 'shape' }>[]
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? [i, ...flat(i.items)] : [i]))
type PathItem = Extract<DrawItem, { t: 'path' }>
const paths = (items: DrawItem[]) => flat(items).filter((i): i is PathItem => i.t === 'path')
const fills = (items: DrawItem[]) => paths(items).flatMap((p) => (p.fill?.t === 'color' ? [p.fill.color] : []))

// ------------------------------------------------------------------ colors (#259)

describe('tint and shade', () => {
  const theme = parseTheme(undefined)
  const el = (n: string, val: string, c: XEl[] = []): XEl => ({ n, a: { val }, c, t: '' })
  const accent = (mod: string, val: string) => drawingColor(el('srgbClr', '4F81BD', [el(mod, val)]), { theme })

  test('are mixed in linear light', () => {
    // 385D8A is the outline Office 2007-2010 gives a blue shape; the two tints are the band colors Office writes for
    // "lighter" table fills of that theme (the issue gives them as "about")
    expect(accent('shade', '50000')).toBe('#385d8a')
    expect(accent('tint', '40000')).toBe('#d0d8e8')
    expect(accent('tint', '20000')).toBe('#e9edf4')
    // by the rule alone: nothing, all, and half of white
    expect(accent('tint', '100000')).toBe('#4f81bd')
    expect(accent('tint', '0')).toBe('#ffffff')
    expect(drawingColor(el('srgbClr', '000000', [el('tint', '50000')]), {})).toBe('#bcbcbc')
    expect(drawingColor(el('srgbClr', 'FFFFFF', [el('shade', '50000')]), {})).toBe('#bcbcbc')
  })

  test('lumMod stays in HSL, and a workbook\'s tint is its own rule', () => {
    expect(accent('lumMod', '50000')).toBe('#254061')
    expect(sheetColor({ n: 'color', a: { rgb: 'FF4F81BD', tint: '0.6' }, c: [], t: '' }, theme)).toBe('#b9cde5')
  })
})

// ------------------------------------------------------------------ hidden (#258)

describe('hidden objects', () => {
  const H = ' hidden="1"'
  const all =
    sp(10, solid('FF0000'), text('HIDDEN SHAPE'), H) +
    pic(11, '', prst('rect'), 'rIdP', H) +
    grp(12, '', sp(13, solid('FF0000'), text('IN A HIDDEN GROUP')), ' hidden="true"') +
    grp(14, '', sp(15, solid('00FF00'), text('shown')) + sp(16, solid('FF0000'), text('HIDDEN CHILD'), H)) +
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="17" name="T"${H}/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="370840"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>HIDDEN TABLE</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>` +
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="18" name="C"${H}/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm()}${prst('line')}<a:ln>${solid('FF0000')}</a:ln></p:spPr></p:cxnSp>` +
    sp(19, solid('00FF00'), text('plain'), ' hidden="0"')

  test('are in no slide, text or page, and stay in the file through edits', async () => {
    const { engine, slide, xml, page } = await open(deck(all, { 'ppt/slideMasters/slideMaster1.xml': (x) => x.replace('</p:spTree>', sp(900, solid('123456'), '', H) + '</p:spTree>') }))
    const m = await slide()
    expect([...new Set(m.els.map((e) => e.top))]).toEqual([14, 19])
    expect(m.els.length).toBe(2)
    expect(slidesToText([m])).not.toContain('HIDDEN')
    const drawn = fills((await page()).items)
    expect(drawn.some((c) => c.r === 255 && c.g === 0)).toBe(false)
    expect(drawn.some((c) => c.r === 0x12)).toBe(false)
    await engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 19, box: { x: 5, y: 5, w: 100, h: 100 } }, { op: 'duplicate', top: 14, id: 500 }]])
    const saved = await xml()
    for (const t of ['HIDDEN SHAPE', 'IN A HIDDEN GROUP', 'HIDDEN TABLE']) expect(saved).toContain(t)
    // (the duplicated group takes its hidden child along, still hidden)
    expect(saved.split('HIDDEN CHILD').length - 1).toBe(2)
    expect(saved.split('hidden="1"').length - 1).toBe(6)
    expect((await slide()).els.length).toBe(3)
  })

  test('a hidden title is not drawn and still names its slide', async () => {
    const title = `<p:sp><p:nvSpPr><p:cNvPr id="30" name="Title" hidden="1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>${text('Named')}</p:sp>`
    const m = await (await open(deck(title))).slide()
    expect(m.els).toEqual([])
    expect(m.title).toBe('Named')
  })
})

// ------------------------------------------------------------------ grpFill (#260)

describe('a:grpFill', () => {
  const G = '<a:grpFill/>'
  test('is the fill of the group, through groups that say it too', async () => {
    const { slide, page } = await open(deck(
      grp(20, solid('00B050'), sp(21, G, text('grpFill 0')) + grp(22, G, sp(23, G))) +
        grp(24, '', sp(25, G, text('no fill to take'))) +
        sp(26, G, text('no group')) +
        grp(27, patt('wdUpDiag'), sp(28, G)) +
        grp(29, solid('FF0000'), sp(30, `${solid('FFFFFF')}<a:ln w="38100">${G}</a:ln>`)),
    ))
    const m = await slide()
    expect(shapes(m, 20).map((s) => s.fill)).toEqual([{ t: 'solid', c: '#00b050' }, { t: 'solid', c: '#00b050' }])
    expect(shapes(m, 24)[0].fill).toEqual({ t: 'none' })
    expect(shapes(m, 26)[0].fill).toEqual({ t: 'none' })
    expect(shapes(m, 27)[0].fill).toMatchObject({ c: '#000000', patt: { prst: 'wdUpDiag' } })
    expect(shapes(m, 29)[0].stroke).toMatchObject({ c: '#ff0000' })
    expect(fills((await page()).items).filter((c) => c.g === 0xb0).length).toBe(2)
  })

  test('the shape keeps saying it after its group is moved, sized and duplicated, and follows the group\'s fill', async () => {
    const { engine, slide, xml } = await open(deck(grp(20, solid('00B050'), sp(21, G, text('a')))))
    await slide()
    await engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 20, box: { x: 10, y: 10, w: 300, h: 100 } }, { op: 'duplicate', top: 20, id: 600 }]])
    await engine.call('pptx.setText', [0, 21, [{ runs: [{ text: 'retyped', src: [0, 0] }] }]])
    const saved = await xml()
    expect(saved.split('<a:grpFill/>').length - 1).toBe(2)
    expect(saved.split('00B050').length - 1).toBe(2)
    expect(shapes(await slide(), 600)[0].fill).toEqual({ t: 'solid', c: '#00b050' })
  })
})

// ------------------------------------------------------------------ table text (#256)

describe('the text of a styled table', () => {
  const STYLE = '{AAAAAAAA-0000-0000-0000-000000000001}'
  const part = (name: string, color: string, attrs = '') => `<a:${name}><a:tcTxStyle${attrs}><a:fontRef idx="minor"/><a:schemeClr val="${color}"/></a:tcTxStyle><a:tcStyle><a:tcBdr/></a:tcStyle></a:${name}>`
  const styles = (xml: string) =>
    xml.replace(/(<a:tblStyleLst[^>]*?)(\/>|>)/, (_, a) => `${a}><a:tblStyle styleId="${STYLE}" styleName="t">${part('wholeTbl', 'dk2')}${part('lastCol', 'accent6')}${part('firstCol', 'accent2', ' i="on"')}${part('lastRow', 'accent3')}${part('seCell', 'accent5')}${part('firstRow', 'lt1', ' b="on"')}${part('nwCell', 'accent4', ' b="off"')}</a:tblStyle>${_.endsWith('/>') ? '</a:tblStyleLst>' : ''}`)
  const cell = (body: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${body}</a:txBody><a:tcPr/></a:tc>`
  const t = (s: string, rPr = '') => `<a:p><a:r><a:rPr lang="en-US">${rPr}</a:rPr><a:t>${s}</a:t></a:r></a:p>`
  const EMPTY = '<a:p><a:endParaRPr lang="en-US"/></a:p>'
  const table = (style: string, rows: string[][]) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="40" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" firstCol="1" lastRow="1" lastCol="1" bandRow="1"><a:tableStyleId>${style}</a:tableStyleId></a:tblPr><a:tblGrid>${rows[0].map(() => '<a:gridCol w="914400"/>').join('')}</a:tblGrid>${rows.map((r) => `<a:tr h="370840">${r.join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const rows = (s: string) => [
    [cell(t('nw')), cell(t('head')), cell(EMPTY)],
    [cell(t('first')), cell(t('body')), cell(t('last'))],
    [cell(t('own', solid(s))), cell('<a:p><a:pPr><a:defRPr>' + solid('010203') + '</a:defRPr></a:pPr><a:r><a:t>cell</a:t></a:r></a:p>'), cell(t('se'))],
  ]
  const run = (m: SlideModel, r: number, c: number) => own(m, 40, 'table').rows[r].cells[c].text!.paras[0].runs[0]

  test('takes the style of its part, under what the cell and the run say and over what is inherited', async () => {
    const { slide } = await open(deck(table(STYLE, rows('FF00FF')), { 'ppt/tableStyles.xml': styles }))
    const m = await slide()
    expect(run(m, 0, 0)).toMatchObject({ color: '#8064a2', b: false, i: true })
    expect(run(m, 0, 1)).toMatchObject({ color: '#ffffff', b: true })
    expect(run(m, 1, 0)).toMatchObject({ color: '#c0504d', i: true })
    expect(run(m, 1, 1)).toMatchObject({ color: '#1f497d' })
    expect(run(m, 1, 2)).toMatchObject({ color: '#f79646' })
    expect(run(m, 2, 0).color).toBe('#ff00ff')
    expect(run(m, 2, 1).color).toBe('#010203')
    expect(run(m, 2, 2).color).toBe('#4bacc6')
  })

  test('the built-in look has white bold header text, and typing there writes neither', async () => {
    const { engine, slide, xml } = await open(deck(table('{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}', rows('FF00FF'))))
    const m = await slide()
    expect(run(m, 0, 1)).toMatchObject({ color: '#ffffff', b: true })
    expect(run(m, 1, 1).color).toBe('#000000')
    // the bands of the built-in look are tints of accent 1, by the same rule
    expect(own(m, 40, 'table').rows.map((r) => r.cells[1].fill)).toEqual([{ t: 'solid', c: '#4f81bd' }, { t: 'solid', c: '#d0d8e8' }, { t: 'solid', c: '#e9edf4' }])
    await engine.call('pptx.setText', [0, 40, [{ k: 0, runs: [{ text: 'typed', src: [0, 0] }] }], [0, 1]])
    await engine.call('pptx.setText', [0, 40, [{ k: 0, runs: [{ text: 'new' }] }], [0, 2]])
    const saved = await xml()
    expect(saved).toContain('typed')
    expect(saved.split('<a:solidFill>').length - 1).toBe(2)
    expect(saved).not.toContain(' b="1"')
    expect(run(await slide(), 0, 2)).toMatchObject({ color: '#ffffff', b: true })
  })
})

// ------------------------------------------------------------------ pictures (#261)

describe('pictures', () => {
  const duo = `<a:duotone><a:prstClr val="black"/>${rgb('00FF00')}</a:duotone>`
  const all = pic(50, '<a:grayscl/>') + pic(51, '<a:alphaModFix amt="20000"/>') + pic(52, duo) + pic(53, '<a:biLevel thresh="50000"/>') + pic(54, '<a:lum bright="70000" contrast="-70000"/>') + pic(55, '', prst('triangle')) + pic(56, '<a:grayscl/>', prst('rect'), 'rIdJ') + pic(57, duo, prst('rect'), 'rIdJ')

  test('effects and outlines are read', async () => {
    const m = await (await open(deck(all))).slide()
    expect(own(m, 50, 'pic').fx).toEqual({ gray: true })
    expect(own(m, 51, 'pic').fx).toEqual({ alpha: 0.2 })
    expect(own(m, 52, 'pic').fx).toEqual({ duotone: ['#000000', '#00ff00'] })
    expect(own(m, 53, 'pic').fx).toEqual({ biLevel: 0.5 })
    expect(own(m, 54, 'pic').fx).toEqual({ lum: { bright: 0.7, contrast: -0.7 } })
    expect(own(m, 55, 'pic').geom).toBe('triangle')
    // the washout of PowerPoint leaves black light, and short of white
    const [l] = pictureLevels(own(m, 54, 'pic').fx)!.levels
    expect(l.intercept[0]).toBeCloseTo(0.805)
    expect(l.slope[0] + l.intercept[0]).toBeCloseTo(0.895)
  })

  test('in a PDF: transparency, the outline, a PNG\'s colors and a gray JPEG', async () => {
    const { page, warnings } = await open(deck(all))
    const groups = (await page()).items.flatMap((i) => (i.t === 'group' ? i.items : []))
    const pics = groups.filter((i) => i.t === 'group')
    const of = (k: number) => flat([pics[k]])
    expect(of(1).some((i) => i.t === 'group' && i.opacity === 0.2)).toBe(true)
    const pixels = async (k: number) => {
      const img = of(k).find((i) => i.t === 'image') as Extract<DrawItem, { t: 'image' }>
      const px = await decodePng(img.image.bytes)
      return [[...px.color.subarray(0, 3)], [...px.color.subarray(px.channels, px.channels + 3)], [...px.alpha!]]
    }
    expect(await pixels(0)).toEqual([[54, 54, 54], [255, 255, 255], [255, 128]])
    expect(await pixels(2)).toEqual([[0, 54, 0], [0, 255, 0], [255, 128]])
    expect(await pixels(3)).toEqual([[0, 0, 0], [255, 255, 255], [255, 128]])
    const clip = of(5).find((i) => i.t === 'group' && i.clip) as Extract<DrawItem, { t: 'group' }>
    expect(clip.clip!.filter((s) => s.k !== 'Z').map((s) => [(s as { x: number }).x, (s as { y: number }).y])).toEqual([[0, 100], [50, 0], [100, 100]])
    expect(paths([pics[6]]).map((p) => p.blend)).toEqual(['color'])
    expect(paths([pics[7]]).map((p) => p.blend)).toEqual([])
    expect(warnings.filter((w) => w.includes('recolored'))).toHaveLength(1)
  })

  test('a moved and duplicated picture keeps its effects in the file', async () => {
    const { engine, slide, xml } = await open(deck(pic(52, duo, prst('hexagon'))))
    await slide()
    await engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 52, box: { x: 9, y: 9, w: 50, h: 50 } }, { op: 'duplicate', top: 52, id: 700 }]])
    const saved = await xml()
    expect(saved.split(duo).length - 1).toBe(2)
    expect(saved.split('prst="hexagon"').length - 1).toBe(2)
  })
})

// ------------------------------------------------------------------ custom paths (#264)

describe('the paths of a custom shape', () => {
  const pt = (x: number, y: number) => `<a:pt x="${x}" y="${y}"/>`
  const box = `<a:moveTo>${pt(0, 0)}</a:moveTo><a:lnTo>${pt(200, 0)}</a:lnTo><a:lnTo>${pt(200, 120)}</a:lnTo><a:lnTo>${pt(0, 120)}</a:lnTo><a:close/>`
  const chevron = `<a:moveTo>${pt(20, 100)}</a:moveTo><a:lnTo>${pt(100, 20)}</a:lnTo><a:lnTo>${pt(180, 100)}</a:lnTo>`
  const cust = (list: string) => `<a:custGeom><a:avLst/><a:gdLst/><a:pathLst>${list}</a:pathLst></a:custGeom>`
  const path = (attrs: string, d: string) => `<a:path w="200" h="120"${attrs}>${d}</a:path>`
  const line = `<a:ln w="12700">${solid('000000')}</a:ln>`
  const shape = (id: number, list: string) => sp(id, solid('FFFF00') + line, '', '', cust(list))

  test('are each filled and outlined as they say', async () => {
    const { slide, page } = await open(deck(shape(60, path(' stroke="0"', box) + path(' fill="none"', chevron)) + shape(61, path('', box)) + shape(62, path(' fill="darken"', box) + path(' fill="lighten" stroke="false"', box))))
    const m = await slide()
    const [a] = shapes(m, 60)
    expect(a.paths!.map((p) => [p.fill, p.stroke])).toEqual([[undefined, false], ['none', undefined]])
    expect(a.path).toBe(a.paths!.map((p) => p.d).join(' '))
    // one plain path is its outline and nothing more
    expect(shapes(m, 61)[0].paths).toBeUndefined()
    const drawn = paths((await page()).items).filter((p) => p.fill?.t !== 'color' || p.fill.color.b !== 255)
    const look = drawn.map((p) => [p.fill?.t === 'color' ? `${p.fill.color.r},${p.fill.color.g},${p.fill.color.b}` : '-', p.stroke ? 'line' : '-'])
    expect(look).toEqual([['255,255,0', '-'], ['-', 'line'], ['255,255,0', '-'], ['-', 'line'], ['153,153,0', '-'], ['-', 'line'], ['255,255,102', '-']])
  })

  test('a fill is shaded in all its colors', () => {
    expect(pathFill({ t: 'solid', c: 'rgba(100,100,100,0.5)' }, 'darkenLess')).toEqual({ t: 'solid', c: 'rgba(80,80,80,0.5)' })
    expect(pathFill({ t: 'grad', css: 'linear-gradient(90deg, #000000 0%, #ffffff 100%)' }, 'lightenLess')).toEqual({ t: 'grad', css: 'linear-gradient(90deg, #333333 0%, #ffffff 100%)' })
  })

  test('100,000 paths are read and drawn in time that grows with them, not with their square', async () => {
    const time = async (n: number) => {
      const { page } = await open(deck(shape(63, path(' fill="lighten"', chevron).repeat(n))))
      const t = performance.now()
      await page()
      return performance.now() - t
    }
    const small = await time(10_000)
    const large = await time(100_000)
    expect(large).toBeLessThan(Math.max(small, 50) * 40)
  }, 60_000)
})

// ------------------------------------------------------------------ patterns (#265)

describe('pattern fills', () => {
  test('a tile has the pixels of the preset, and a line takes the mix of the two colors', async () => {
    expect(patternCover('pct50')).toBe(0.5)
    expect(patternCover('wdUpDiag')).toBe(0.375)
    expect(patternSvg('horz', '#000000', '#ffffff')).toContain('<path d="M0 0h8v1h-8z" fill="#000000"/>')
    const { slide, page } = await open(deck(sp(70, `${patt('wdUpDiag')}<a:ln w="38100">${patt('pct50', 'FF0000', '0000FF')}</a:ln>`, text('x'))))
    expect(shapes(await slide(), 70)[0]).toMatchObject({ fill: { t: 'solid', c: '#000000', patt: { prst: 'wdUpDiag', bg: '#ffffff' } }, stroke: { c: '#800080' } })
    expect(fills((await page()).items)).toContainEqual({ r: 159, g: 159, b: 159, a: 1 })
  })
})

// ------------------------------------------------------------------ presets and their areas

/** whether a point of a w × h box lies in one of the areas, each filled by itself */
const covered = (areas: string[], w: number, h: number, x: number, y: number) => areas.some((d) => insidePath(parsePath(d), w, h)(x / w, y / h))

describe('the area of a preset', () => {
  const names = presetNames()
  // what has a real hole in its middle, or nothing there
  const HOLES = [
    'bentArrow', 'bentUpArrow', 'blockArc', 'circularArrow', 'cornerTabs', 'curvedDownArrow', 'curvedLeftArrow', 'curvedRightArrow',
    'curvedUpArrow', 'diagStripe', 'donut', 'frame', 'halfFrame', 'leftCircularArrow', 'leftRightCircularArrow', 'leftUpArrow', 'mathEqual',
    'moon', 'plaqueTabs', 'squareTabs', 'swooshArrow', 'uturnArrow',
  ]

  test('the middle of every preset is filled, but for those with a hole there: no line of decoration cuts one', () => {
    expect(names.length).toBe(187)
    const empty = names.filter((g) => {
      if (LINE_GEOMS.has(g)) return false
      const areas = shapeParts({ geom: g }, 200, 100).filter((p) => p.fill !== 'none').map((p) => p.d)
      // (an arc's pie is its top right quarter)
      return !(g === 'arc' ? covered(areas, 200, 100, 140, 30) : covered(areas, 200, 100, 101, 51))
    })
    expect(empty.sort()).toEqual([...HOLES].sort())
  })

  test('a cylinder has no hole under its lid, which is lighter than its body', async () => {
    for (const g of ['can', 'flowChartMagneticDisk']) {
      const areas = shapeParts({ geom: g }, 100, 100).filter((p) => p.fill !== 'none').map((p) => p.d)
      expect(covered(areas, 100, 100, 50, 19)).toBe(true)
    }
    const { page } = await open(deck(sp(80, solid('4F81BD'), '', '', prst('can')) + pic(81, '', prst('can'))))
    const items = (await page()).items
    const shaped = paths(items).filter((p) => p.fill?.t === 'color' && p.fill.color.b === 0xbd)
    expect(shaped).toHaveLength(1)
    // the lid over it, lighter
    expect(fills(items)).toContainEqual({ r: 149, g: 179, b: 215, a: 1 })
    const clips = flat(items).flatMap((i) => (i.t === 'group' && i.clip && i.clip.length < 30 && i.clipRule === 'evenodd' ? [i.clip] : []))
    // (the body and the lid on it)
    expect(clips).toHaveLength(2)
    expect(clips.some((c) => insidePath(c, 100, 100)(0.5, 0.19))).toBe(true)
    // the line along the picture still draws the front edge of the lid
    expect(pictureOutline({ geom: 'can' }, 100, 100)!.line).toContain('M100 12.5 A50 12.5 0 0 1 0 12.5')
  })

  test('a picture cut to several paths is cut to what they enclose together', async () => {
    const pt = (x: number, y: number) => `<a:pt x="${x}" y="${y}"/>`
    const square = (at: number) => `<a:path w="100" h="100"><a:moveTo>${pt(at, at)}</a:moveTo><a:lnTo>${pt(at + 60, at)}</a:lnTo><a:lnTo>${pt(at + 60, at + 60)}</a:lnTo><a:lnTo>${pt(at, at + 60)}</a:lnTo><a:close/></a:path>`
    const { page } = await open(deck(pic(82, '', `<a:custGeom><a:pathLst>${square(0)}${square(40)}</a:pathLst></a:custGeom>`)))
    const cuts = flat((await page()).items).flatMap((i) => (i.t === 'group' && i.clip && i.clipRule === 'evenodd' ? [i] : []))
    expect(cuts).toHaveLength(2)
    expect(cuts.every((c) => flat(c.items).some((i) => i.t === 'image'))).toBe(true)
    // (where they overlap is in both: no hole)
    expect(cuts.map((c) => insidePath(c.clip!, 100, 100)(0.5, 0.5))).toEqual([true, true])
  })
})

// ------------------------------------------------------------------ the shadow of a see-through picture

describe('the shadow of a picture', () => {
  const shadow = '<a:effectLst><a:outerShdw dist="95250"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>'
  const faint = '<a:alphaModFix amt="20000"/>'
  /** how opaque each image and black path is, through the groups around it */
  const seen = (items: DrawItem[], k = 1): [string, number][] =>
    items.flatMap((i): [string, number][] =>
      i.t === 'group' ? seen(i.items, k * (i.opacity ?? 1)) : i.t === 'image' ? [[i.image.type === 'image/png' ? `${i.w.toFixed(0)}` : 'jpeg', k]] : i.t === 'path' && i.fill?.t === 'color' && i.fill.color.r === 0 ? [['black', k]] : [],
    )

  test('is as faint as the picture: its frame\'s', async () => {
    const { page } = await open(deck(pic(83, faint, prst('rect'), 'rIdJ', '', shadow)))
    expect(seen((await page()).items)).toEqual([['black', 0.2], ['jpeg', 0.2]])
  })

  test('is as faint as the picture: the one cast by what a PNG shows, also in a group', async () => {
    const src = deck(grp(84, '', pic(85, faint, prst('rect'), 'rIdP', '', shadow)))
    const all = seen((await (await open(src)).page()).items)
    expect(all.map((x) => x[1])).toEqual([0.2, 0.2])
    // (a PNG half see-through on its own: its shadow is made of its own alpha, as before)
    const own = seen((await (await open(deck(pic(86, '', prst('rect'), 'rIdP', '', shadow)))).page()).items)
    expect(own).toHaveLength(2)
    expect(own.map((x) => x[1])).toEqual([1, 1])
  })
})

// ------------------------------------------------------------------ links, lines

describe('links in styled text', () => {
  const link = (rPr = '') => `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US">${rPr}<a:hlinkClick r:id="rIdL"/></a:rPr><a:t>go</a:t></a:r></a:p></p:txBody>`
  const style = '<p:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
  const rels = (x: string) => x.replace('</Relationships>', '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')

  test('have the link color over a shape\'s style and a table\'s, and under the run\'s own', async () => {
    const styled = (id: number, rPr = '') => `<p:sp>${nv(id)}<p:spPr>${xfrm()}${prst('rect')}</p:spPr>${style}${link(rPr)}</p:sp>`
    const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="92" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="370840"><a:tc>${link().replaceAll('p:txBody', 'a:txBody')}</a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    const z = unzipSync(deck(styled(90) + styled(91, solid('FF00FF')) + table))
    const withRels = zipSync({ ...z, 'ppt/slides/_rels/slide1.xml.rels': strToU8(rels(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']))) })
    const m = await (await open(withRels)).slide()
    expect(shapes(m, 90)[0].text!.paras[0].runs[0].color).toBe('#0000ff')
    expect(shapes(m, 91)[0].text!.paras[0].runs[0].color).toBe('#ff00ff')
    expect(own(m, 92, 'table').rows[0].cells[0].text!.paras[0].runs[0].color).toBe('#0000ff')
  })
})

describe('a link that keeps the color of its text', () => {
  const rels = (x: string) => x.replace('</Relationships>', '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')
  const style = '<p:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
  const ext = (inner: string, uri = '{A12FA001-AC4F-418D-AE19-62706E023703}') => `<a:ext uri="${uri}">${inner}</a:ext>`
  const TX = ext('<ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/>')
  const run = (exts: string, rPr = '') => `<a:r><a:rPr lang="en-US">${rPr}<a:hlinkClick r:id="rIdL">${exts && `<a:extLst>${exts}</a:extLst>`}</a:hlinkClick></a:rPr><a:t>go</a:t></a:r>`
  const shape = (id: number, r: string, styled = true, pPr = '') =>
    `<p:sp>${nv(id)}<p:spPr>${xfrm()}${prst('rect')}</p:spPr>${styled ? style : ''}<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${pPr}${r}</a:p></p:txBody></p:sp>`
  const first = async (shapesXml: string, id: number) => {
    const { slide } = await open(deck(shapesXml, { 'ppt/slides/_rels/slide1.xml.rels': rels }))
    return shapes(await slide(), id)[0].text!.paras[0]
  }

  test('has the inherited color, or none, from whichever extension says so', async () => {
    const inherited = (await first(shape(96, run(TX)), 96)).runs[0]
    expect(inherited).toMatchObject({ color: '#ffffff', u: true })
    expect((await first(shape(96, run(ext('', '{other}') + TX)), 96)).runs[0].color).toBe('#ffffff')
    // (nothing to inherit: the color of any text without one)
    const none = (await first(shape(96, run(TX), false), 96)).runs[0]
    const plain = (await first(shape(96, '<a:r><a:t>go</a:t></a:r>', false), 96)).runs[0]
    expect(none.color).toBe(plain.color)
    expect(none.u).toBe(true)
    expect((await first(shape(96, run('')), 96)).runs[0].color).toBe('#0000ff')
    expect((await first(shape(96, run(TX, solid('FF00FF'))), 96)).runs[0].color).toBe('#ff00ff')
  })

  test('the bullet of a paragraph that starts with a link has the color of its text', async () => {
    const p = await first(shape(97, run(''), true, '<a:pPr><a:buChar char="•"/></a:pPr>'), 97)
    expect(p.runs[0].color).toBe('#0000ff')
    expect(p.bullet?.color).toBe('#ffffff')
  })
})

describe('outlines from a group and from what a shape inherits', () => {
  test('a picture\'s line takes the group\'s fill', async () => {
    const { slide } = await open(deck(grp(93, solid('00B050'), pic(94, '', prst('rect'), 'rIdP', '', '<a:ln w="38100"><a:grpFill/></a:ln>'))))
    expect(own(await slide(), 93, 'pic').stroke).toMatchObject({ c: '#00b050' })
  })

  test('a hidden shape\'s inherited outline is one: a change of its weight writes no color over it', async () => {
    const title = '<p:sp><p:nvSpPr><p:cNvPr id="95" name="Title" hidden="1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
    const { engine, slide, xml } = await open(
      deck(title, { 'ppt/slideLayouts/slideLayout1.xml': (x) => x.replace('</a:xfrm></p:spPr>', `</a:xfrm><a:ln>${solid('FF0000')}</a:ln></p:spPr>`) }),
    )
    await slide()
    await engine.call('pptx.shapes', [0, [{ op: 'line', top: 95, w: 4 }]])
    const saved = await xml()
    expect(saved).toContain('<a:ln w="50800"/>')
    expect(saved).not.toContain('tx1')
  })
})
