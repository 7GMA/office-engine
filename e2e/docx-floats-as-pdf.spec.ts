/**
 * A float that takes no room (behind or in front of the text, and any in a header or footer) stands on screen where the
 * PDF of the same file has it, and the lines of the text are those of the PDF.
 */
import { beforeEach, describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { artLines } from '../src/core/docx/wordart'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, type DocxParts } from '../test/docx-builder'
import { floatArt, floatBox, floatChart, floatGroup, floatParts, floatPicture, floatShape, type Anchor } from '../test/floats-fixtures'
import { buildFont } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser({ args: ['--font-render-hinting=none'] })

const CODES = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const FONT = buildFont({ family: 'Line Test', advances: [500, ...CODES.map((c) => (c === 32 ? 250 : 380 + ((c * 67) % 290)))], chars: CODES.map((c, i) => [c, i + 1]), hhea: [930, -240, 90], win: [930, 240], typo: [930, -240, 90] })

const WORDS = 'the of a water average treaty voyage office file final define report answer latter yellow tone area early later count total note list page line same as'.split(' ')
let seed = 11
const random = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const sentence = (words: number) => Array.from({ length: words }, () => WORDS[random(WORDS.length)]).join(' ')
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const para = (runs: string, pPr = '') => `<w:p><w:pPr><w:spacing w:before="120" w:after="80"/>${pPr}</w:pPr>${runs}</w:p>`
const text = (n: number) => Array.from({ length: n }, (_, i) => para(run(`${i + 1}. ${sentence(8 + random(30))}`))).join('')
/** a paragraph with the float in the middle of its text */
const holding = (float: string, pPr = '') => para(run(`${sentence(6)} `) + float + run(sentence(20)), pPr)

const A4 = (extra = '', w = 11906, h = 16838, left = 1134) => `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="${left}" w:header="567" w:footer="567" w:gutter="0"/>${extra}`
const sect = (inner: string) => `<w:sectPr>${inner}</w:sectPr>`

interface Doc {
  body: string
  sectPr?: string
  settings?: string
  header?: string
  footer?: string
}

async function docx({ body, sectPr = A4(), settings, header, footer }: Doc): Promise<Blob> {
  const parts = await floatParts()
  const files = { ...parts.files } as Record<string, string | Uint8Array>
  let { rels, types } = parts as { rels: string; types: string }
  let refs = ''
  for (const [kind, tag, xml] of [['header', 'hdr', header], ['footer', 'ftr', footer]] as const) {
    if (xml === undefined) continue
    files[`word/${kind}1.xml`] = `<?xml version="1.0"?><w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml">${xml}</w:${tag}>`
    files[`word/_rels/${kind}1.xml.rels`] = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts.rels}</Relationships>`
    rels += `<Relationship Id="r${kind}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${kind}1.xml"/>`
    types += `<Override PartName="/word/${kind}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`
    refs += `<w:${kind}Reference w:type="default" r:id="r${kind}"/>`
  }
  return bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:cs="Line Test"/><w:sz w:val="22"/>', sectPr: refs + sectPr, settings, files, rels, types } as DocxParts)
}

async function pdfPages(blob: Blob): Promise<Page[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Line Test', src: FONT }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
}

interface At {
  page: number
  x: number
  y: number
}

/** where the PDF draws what is no text, line or fill of a page: pictures, and the groups a float is drawn as */
function drawnAt(pages: Page[]): At[] {
  const out: At[] = []
  const walk = (items: DrawItem[], page: number) => {
    for (const i of items) {
      if (i.t === 'image') out.push({ page, x: i.x, y: i.y })
      else if (i.t === 'group') {
        const [a, b, c, d, e, f] = i.transform ?? [1, 0, 0, 1, 0, 0]
        if (i.transform && a === 1 && !b && !c && d === 1 && (e || f)) out.push({ page, x: e, y: f })
        else walk(i.items, page)
      }
    }
  }
  pages.forEach((p, n) => walk(p.items, n))
  return out
}

/** the text of each line of each page of the PDF: the body's */
function printed(pages: Page[]): string[][] {
  type Text = Extract<DrawItem, { t: 'text' }>
  return pages.map((p) => {
    const lines = new Map<number, Text[]>()
    // (top level only: the text of a float is in the group it is drawn as)
    for (const t of p.items) if (t.t === 'text') lines.set(Math.round(t.y * 10), [...(lines.get(Math.round(t.y * 10)) ?? []), t])
    // (lines of two columns or cells whose baselines are near are one, as on screen)
    const merged: { y: number; ts: Text[] }[] = []
    for (const [y, ts] of [...lines].sort((a, b) => a[0] - b[0])) {
      const last = merged.at(-1)
      if (last && y / 10 - last.y < 4) last.ts.push(...ts)
      else merged.push({ y: y / 10, ts })
    }
    return merged.map(({ ts }) => ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').replace(/\s+/g, ''))
  })
}

/** the lines of each page on screen (not what floats hold), without their spaces */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].map((page) => {
      const lines: { y: number; x: number; t: string }[] = []
      const range = document.createRange()
      for (const p of page.querySelectorAll('.de-page-body [data-pa]')) {
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
          if (n.parentElement!.closest('.de-float, .de-float-of')) continue
          for (let i = 0; i < n.length; i++) {
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const r = range.getClientRects()[0]
            if (r && /[^\s\u200b]/.test(n.data[i])) lines.push({ y: r.top + r.height / 2, x: r.left, t: n.data[i] })
          }
        }
      }
      // (by place: a line of two cells or columns is one, as in the PDF)
      lines.sort((a, b) => a.y - b.y)
      const out: { y: number; chars: typeof lines }[] = []
      for (const c of lines) {
        const last = out.at(-1)
        if (last && c.y - last.y < 4) last.chars.push(c)
        else out.push({ y: c.y, chars: [c] })
      }
      return out.map((l) => l.chars.sort((a, b) => a.x - b.x).map((c) => c.t).join(''))
    }),
  )

interface Box extends At {
  w: number
  h: number
}

/** the boxes of the floats on screen, in the px of their page: what is drawn in each */
const boxes = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].flatMap((page, n) => {
      const from = page.getBoundingClientRect()
      const z = from.width / (page as HTMLElement).offsetWidth || 1
      return [...page.querySelectorAll('.de-float:not(.de-float-mark)')].map((el) => {
        const drawn = el.querySelector('img, .de-pic, .de-tbox, .de-ddgm') ?? el
        const r = drawn.getBoundingClientRect()
        return { page: n, x: (r.left - from.left) / z, y: (r.top - from.top) / z, w: r.width / z, h: r.height / z }
      })
    }),
  ) as Promise<Box[]>

async function open(doc: Doc, params: Record<string, string | boolean> = {}) {
  const blob = await docx(doc)
  const bytes = Buffer.from(await blob.arrayBuffer())
  const pages = await pdfPages(blob)
  const v = await viewer(
    { src: 'gen/floats.docx', editable: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]), ...params },
    {
      viewport: { width: 1600, height: 6000 },
      setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })),
    },
  )
  await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages .de-page-inner').length >= n, pages.length)
  await v.page.waitForTimeout(400)
  return { v, pages }
}

/** every float on screen is where the PDF draws one, and the text is set as there */
async function same(doc: Doc, floats: number, { zoom = false, lines = true } = {}) {
  const { v, pages } = await open(doc)
  if (zoom) {
    for (let i = 0; i < 8 && (await v.page.locator('.de-zoom span').innerText()) !== '150%'; i++) {
      const now = parseInt(await v.page.locator('.de-zoom span').innerText()) || 100
      await v.page.locator(`button[aria-label="Zoom ${now < 150 ? 'in' : 'out'}"]`).click()
    }
    await v.page.waitForTimeout(500)
  }
  const pdf = drawnAt(pages)
  const got = await boxes(v)
  expect(pdf.length).toBeGreaterThanOrEqual(floats)
  expect(got.length).toBe(floats)
  if (process.env.DBG) console.log('BOX', JSON.stringify({ pdf, got }))
  for (const box of got) {
    const near = pdf.filter((p) => p.page === box.page).sort((a, b) => Math.hypot(a.x - box.x, a.y - box.y) - Math.hypot(b.x - box.x, b.y - box.y))[0]
    expect({ float: got.indexOf(box), page: box.page, dx: Math.abs((near?.x ?? -1e6) - box.x) <= 1 ? 0 : (near?.x ?? -1e6) - box.x, dy: Math.abs((near?.y ?? -1e6) - box.y) <= 1 ? 0 : (near?.y ?? -1e6) - box.y }).toEqual({ float: got.indexOf(box), page: box.page, dx: 0, dy: 0 })
  }
  if (lines) expect(await shown(v)).toEqual(printed(pages))
  expect(v.errors).toEqual([])
  return { v, pages, got }
}

const size = { w: 3, h: 2 }
const pictureAt = (a: Omit<Anchor, 'w' | 'h'>) => floatPicture({ ...size, ...a })

describe('a float over or behind the text stands where the PDF has it', () => {
  // (each test has a text of its own, whichever of them run)
  beforeEach(() => void (seed = 12))

  const frames: [string, Omit<Anchor, 'w' | 'h'>][] = [
    ['the page', { hRel: 'page', x: 4, vRel: 'page', y: 6, behind: true }],
    ['the margins', { hRel: 'margin', hAlign: 'right', vRel: 'margin', vAlign: 'bottom' }],
    ['the column and the paragraph', { hRel: 'column', x: 2.5, vRel: 'paragraph', y: 0.5 }],
    ['the middle of the page', { hRel: 'page', hAlign: 'center', vRel: 'page', vAlign: 'center', behind: true }],
    ['the margins beside', { hRel: 'rightMargin', x: 0.1, vRel: 'topMargin', y: 0.1 }],
    ['the line, to the left of the column', { hRel: 'character', x: -0.8, vRel: 'line', y: -0.3 }],
  ]
  for (const [name, a] of frames)
    test(`a picture placed by ${name}`, async () => {
      await same({ body: text(2) + holding(pictureAt(a)) + text(3) }, 1)
    })

  test('a paragraph with a border and shading', async () => {
    const boxed = '<w:pBdr><w:top w:val="single" w:sz="12" w:space="6"/><w:bottom w:val="single" w:sz="12" w:space="6"/></w:pBdr><w:shd w:val="clear" w:fill="EEEEEE"/>'
    await same({ body: text(2) + holding(pictureAt({ x: 2, y: 1 }), boxed) + text(2) }, 1)
  })

  test('paragraphs that hold nothing but their float are one empty line high', async () => {
    await same({ body: text(1) + para(pictureAt({ x: 8 })) + para(pictureAt({ x: 12, y: 1 }) + floatShape({ ...size, x: 1, y: 2 })) + text(3) }, 3)
  })

  test('inside and outside on facing pages', async () => {
    const two = holding(pictureAt({ hRel: 'margin', hAlign: 'inside', vRel: 'margin', vAlign: 'top' })) + text(30) + holding(pictureAt({ hRel: 'page', hAlign: 'outside', vRel: 'page', y: 2 }))
    const { got } = await same({ body: two, settings: '<w:mirrorMargins/>', sectPr: A4('', 11906, 16838, 2268) }, 2)
    expect(got.map((b) => b.page)).toEqual([0, 1])
  })

  test('the anchor far down a paragraph that a page cuts: the float is on the page the paragraph starts on', async () => {
    const long = para(run(sentence(300) + ' ') + pictureAt({ hRel: 'margin', x: 5, vRel: 'paragraph', y: 0.5, behind: true }) + run(sentence(20)))
    const { got, v } = await same({ body: text(19) + long + text(2) }, 1)
    expect(got[0].page).toBe(0)
    // (the object's character is on the next page, where its text is)
    expect(await v.page.locator('.de-page-inner').nth(1).locator('.de-float-mark, .de-float').count()).toBe(1)
    expect(await v.page.locator('.de-page-inner').nth(0).locator('.de-float-of').count()).toBe(1)
  })

  test('a turned picture and a cut one', async () => {
    await same({ body: text(1) + holding(floatPicture({ w: 4, h: 2, rot: 30, x: 2 })) + holding(floatPicture({ ...size, x: 9 }, '<a:srcRect r="50000"/>')) + text(2) }, 2)
  })

  test('text boxes: a kept size, and one that grows, aligned at the foot and the middle of the page', async () => {
    const words = ['one', 'two', 'three', 'four', 'five', 'six']
    await same({ body: text(1) + holding(floatBox({ w: 4, h: 3, hRel: 'page', x: 3, vRel: 'page', y: 8, behind: true }, words.slice(0, 2))) + holding(floatBox({ w: 4, h: 1, hRel: 'margin', hAlign: 'right', vRel: 'margin', vAlign: 'bottom' }, words, true)) + holding(floatBox({ w: 4, h: 1, hRel: 'margin', hAlign: 'center', vRel: 'page', vAlign: 'center' }, words, true)) + text(2) }, 3)
  })

  test('a drawn shape, a group and a chart', async () => {
    await same({ body: text(1) + holding(floatShape({ w: 4, h: 2, x: 1, y: 0.3 })) + holding(floatGroup({ w: 4, h: 2, x: 6 })) + holding(floatChart({ w: 5, h: 3, hRel: 'page', x: 10, vRel: 'page', y: 12, behind: true })) + text(2) }, 3)
  })

  test('WordArt behind the page', async () => {
    const { v, pages } = await open({ body: text(3), header: para(floatArt('DRAFT', 12, 4, 3, 10)) })
    const [box] = await boxes(v)
    const art = pages[0].items.filter((i): i is Extract<DrawItem, { t: 'group' }> => i.t === 'group' && !!i.transform && i.items.length > 0)[0]
    const [, , , , e, f] = art.transform!
    expect(Math.abs(e - box.x)).toBeLessThanOrEqual(1)
    expect(Math.abs(f - (box.y + box.h / 2 + artLines('DRAFT', box.h)[0].base))).toBeLessThanOrEqual(1)
    expect(await shown(v)).toEqual(printed(pages))
  })

  const cell = (inner: string, w = 4535) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
  const table = (a: string, b: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4535"/><w:gridCol w:w="4535"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`

  test('in a table cell: by the cell, by the page, and outside the cell', async () => {
    const inCell = holding(pictureAt({ x: 0.5, y: 0.5 }))
    const byPage = holding(floatPicture({ ...size, hRel: 'column', x: 1, vRel: 'page', y: 12 }))
    const out = holding(floatPicture({ ...size, hRel: 'column', x: 1, y: 1, inCell: false, behind: true }))
    await same({ body: text(2) + table(text(1) + inCell, byPage) + table(out, text(2)) + text(2) }, 3)
  })

  test('in the second column', async () => {
    const body = text(44) + holding(pictureAt({ x: 0.5, y: 0.2 })) + holding(floatPicture({ ...size, hRel: 'column', hAlign: 'right', vRel: 'margin', y: 1 })) + text(4)
    const { got } = await same({ body, sectPr: A4('<w:cols w:num="2" w:space="567"/>') }, 2)
    expect(got[0].x).toBeGreaterThan(400)
  })

  test('a section of another size', async () => {
    const first = text(3) + `<w:p><w:pPr>${sect(A4())}</w:pPr></w:p>`
    const body = first + text(2) + holding(pictureAt({ hRel: 'margin', hAlign: 'center', vRel: 'margin', y: 3 })) + holding(pictureAt({ hRel: 'page', hAlign: 'right', vRel: 'page', vAlign: 'bottom' })) + text(2)
    const { got } = await same({ body, sectPr: A4('', 16838, 11906, 2000) }, 2)
    expect(got[0].page).toBe(1)
  })

  test('zoomed to 150 %', async () => {
    const body = text(1) + holding(pictureAt({ hRel: 'margin', hAlign: 'right', y: 0.5 })) + holding(floatBox({ w: 4, h: 2, hRel: 'page', x: 3, vRel: 'page', y: 12 }, ['zoomed'])) + text(2)
    const { v } = await same({ body }, 2, { zoom: true })
    expect(await v.page.locator('.de-zoom span').innerText()).toBe('150%')
  })

  test('in a header and a footer, whatever their wrap', async () => {
    const header = para(floatPicture({ ...size, h: 1.5, hRel: 'margin', hAlign: 'right', vRel: 'page', y: 0.5, wrap: '<wp:wrapSquare wrapText="bothSides"/>' })) + para(floatShape({ w: 2, h: 2, hRel: 'page', x: 1, vRel: 'paragraph', y: 3, behind: true }))
    const footer = para(floatBox({ w: 4, h: 1, x: 1, y: -0.5, wrap: '<wp:wrapTopAndBottom/>' }, ['page foot'])) + para(floatPicture({ ...size, x: 9, y: -1 }))
    await same({ body: text(4), header, footer }, 4)
  })
})
