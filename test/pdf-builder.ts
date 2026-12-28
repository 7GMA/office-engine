/**
 * PDF files for the PDF view's tests and the playground, written by the engine's own PDF writer in the fonts every PDF
 * reader has (Helvetica: no font file embedded, nothing licensed): the sample (portrait pages and a landscape one, a
 * link, an outline) and long files of numbered pages.
 */
import { FontBook } from '../src/core/font/book'
import { layoutParagraphs, type ParaSpec, type RunStyle } from '../src/core/draw/text'
import type { DrawItem, Page, Rgba } from '../src/core/draw/types'
import { writePdf } from '../src/core/pdf/writer'

const INK: Rgba = { r: 32, g: 33, b: 36, a: 1 }
const ACCENT: Rgba = { r: 26, g: 115, b: 232, a: 1 }
/** Letter, in px */
const W = 816
const H = 1056
const MARGIN = 96

const style = (size: number, over: Partial<RunStyle> = {}): RunStyle => ({ font: 'Helvetica', size, color: INK, ...over })
const para = (runs: ParaSpec['runs'], over: Partial<ParaSpec> = {}): ParaSpec => ({ runs, align: 'left', marL: 0, indent: 0, before: 0, after: 12, emptySize: 14, lineMult: 1.35, ...over })
const text = (s: string, size = 14, over: Partial<RunStyle> = {}) => ({ text: s, style: style(size, over) })

async function page(paras: ParaSpec[], title: string, w = W, h = H): Promise<Page> {
  const book = new FontBook([])
  const out = await layoutParagraphs(book, paras, w - MARGIN * 2)
  const items: DrawItem[] = [{ t: 'group', transform: [1, 0, 0, 1, MARGIN, MARGIN], items: out.items }]
  return { w, h, items, title }
}

/** the playground's sample.pdf: three Letter pages and a landscape one, a link, an outline of the pages' titles */
export async function samplePdf(): Promise<Uint8Array> {
  const pages = [
    await page(
      [
        para([text('office-engine', 34, { bold: true })], { after: 6 }),
        para([text('A PDF file, shown as it is', 18, { color: { r: 95, g: 99, b: 104, a: 1 } })], { after: 28 }),
        para([text('The pages of a PDF file are drawn by pdf.js, and its text is laid over them: select it with the mouse, copy it, find it.')]),
        para([text('The quick brown fox jumps over the lazy dog.')]),
        para([text('Read more on '), text('p10node.github.io/office-engine', 14, { color: ACCENT, underline: true, href: 'https://p10node.github.io/office-engine/' }), text('.')]),
      ],
      'office-engine',
    ),
    await page(
      [
        para([text('Quarterly numbers', 24, { bold: true })], { after: 16 }),
        para([text('Revenue grew 24% over the quarter, units 18%, and the margin held at 31%.')]),
        para([text('North led the regions; East and West followed within two points of each other.')]),
      ],
      'Quarterly numbers',
    ),
    await page(
      [
        para([text('Pages and zoom', 24, { bold: true })], { after: 16 }),
        para([text('Only the pages near the view are drawn: a long file opens at once and scrolls smoothly.')]),
        para([text('Zoom in and out, or fit the width of the page to the view.')]),
      ],
      'Pages and zoom',
    ),
    await page(
      [
        para([text('A landscape page', 24, { bold: true })], { after: 16 }),
        para([text('Pages of a file need not share a size: this one is turned on its side.')]),
      ],
      'A landscape page',
      H,
      W,
    ),
  ]
  return writePdf(pages, { title: 'office-engine sample', author: 'office-engine' })
}

/** a file of `count` Letter pages, each saying its number ("Page 12 of 300") */
export async function longPdf(count: number): Promise<Uint8Array> {
  const pages: Page[] = []
  for (let i = 1; i <= count; i++) pages.push(await page([para([text(`Page ${i} of ${count}`, 28, { bold: true })]), para([text(`Text of page ${i}.`)])], `Page ${i}`))
  return writePdf(pages, { title: `${count} pages` })
}

/**
 * A file of `pages` pages of 595 × 842 pt with a bookmark and, on the first page, a link to `dest` (`/XYZ 100 700 null`,
 * what comes after the page) on page `on`, turned by its `/Rotate`. The word "Target" stands at `at`, as it is read
 * once turned.
 */
export function destPdf({ dest, rotate = 0, on = 2, pages = 3, at = [100, 700] }: { dest: string; rotate?: number; on?: number; pages?: number; at?: [number, number] }): Uint8Array {
  const kid = (i: number) => 6 + i * 2
  const m = { 90: '0 1 -1 0', 180: '-1 0 0 -1', 270: '0 -1 1 0' }[rotate] ?? '1 0 0 1'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /Outlines 4 0 R >>',
    `<< /Type /Pages /Kids [${Array.from({ length: pages }, (_, i) => `${kid(i)} 0 R`).join(' ')}] /Count ${pages} >>`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /First 5 0 R /Last 5 0 R /Count 1 >>',
    `<< /Title (To the target) /Parent 4 0 R /Dest [${kid(on - 1)} 0 R ${dest}] >>`,
  ]
  for (let i = 0; i < pages; i++) {
    const mine = i === on - 1
    const text = `BT /F1 20 Tf ${mine ? `${m} ${at.join(' ')} Tm (Target) Tj` : `100 700 Td (Page ${i + 1}) Tj`} ET`
    const link = i ? '' : ` /Annots [<< /Type /Annot /Subtype /Link /Rect [90 690 200 725] /Border [0 0 0] /Dest [${kid(on - 1)} 0 R ${dest}] >>]`
    objects.push(`<< /Type /Page /Parent 2 0 R${mine && rotate ? ` /Rotate ${rotate}` : ''} /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >> /Contents ${kid(i) + 1} 0 R${link} >>`, `<< /Length ${text.length} >>\nstream\n${text}\nendstream`)
  }
  return pdfOf(objects)
}

/** the file of these objects, numbered from 1, the first the catalog */
function pdfOf(objects: string[]): Uint8Array {
  let out = '%PDF-1.4\n'
  const at = objects.map((b, i) => {
    const o = out.length
    out += `${i + 1} 0 obj\n${b}\nendobj\n`
    return `${String(o).padStart(10, '0')} 00000 n \n`
  })
  return new TextEncoder().encode(`${out}xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${at.join('')}trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${out.length}\n%%EOF`)
}

/** a page of each size (points), with its number on it */
export function sizedPdf(sizes: readonly (readonly [number, number])[]): Uint8Array {
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', `<< /Type /Pages /Kids [${sizes.map((_, i) => `${4 + i * 2} 0 R`).join(' ')}] /Count ${sizes.length} >>`, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
  sizes.forEach(([w, h], i) => {
    const text = `BT /F1 40 Tf 60 ${h - 80} Td (Page ${i + 1}) Tj ET`
    objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Resources << /Font << /F1 3 0 R >> >> /Contents ${5 + i * 2} 0 R >>`, `<< /Length ${text.length} >>\nstream\n${text}\nendstream`)
  })
  return pdfOf(objects)
}
