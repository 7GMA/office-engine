import { SAVES_SOURCE } from '../../core/plain'
import type { OpenResult } from '../../core/worker/protocol'

/**
 * A picture as an Office file takes it. Word and PowerPoint have no SVG without a raster beside it, and no WebP at all:
 * an SVG is drawn to a PNG (the SVG kept beside it), a WebP to a PNG, or a JPEG when nothing of it is transparent.
 *
 * Drawn here, by the one who inserts: a canvas is the page's, and a room's copies are sent the same bytes.
 */
export interface OfficePicture {
  bytes: ArrayBuffer
  ext: string
  /** the SVG that `bytes` is the raster of */
  svg?: ArrayBuffer
}

/** the long side of the raster of an SVG: three times its size, sharp for a small one, bounded for a large one */
const svgSide = (long: number) => Math.min(4096, Math.max(1024, long * 3))
/** the longest side a canvas is asked for */
const MOST_SIDE = 8192

/**
 * `file` as it goes into the document. As it is where the document is saved in its own format, which keeps it so (a
 * Markdown or HTML file, an OpenDocument text), and where it cannot be drawn (no canvas, a picture the browser does not
 * show): the console says why then.
 */
export async function officePicture(file: Blob, info?: OpenResult): Promise<OfficePicture> {
  const ext = (file.type.split('/')[1] ?? 'png').replace('svg+xml', 'svg').replace('jpeg', 'jpg')
  const bytes = await file.arrayBuffer()
  if ((ext !== 'svg' && ext !== 'webp') || (info?.imported && SAVES_SOURCE.has(info.imported)) || info?.ext === 'odt') return { bytes, ext }
  try {
    const drawn = await draw(file, ext === 'svg' ? svgUrl(bytes) : null)
    if (drawn) return ext === 'svg' ? { ...drawn, svg: bytes } : drawn
    console.warn(`[office-engine] no canvas: the ${ext.toUpperCase()} picture is saved without a PNG or JPEG of it`)
  } catch (e) {
    console.warn(`[office-engine] the ${ext.toUpperCase()} picture could not be drawn: it is saved without a PNG or JPEG of it`, e)
  }
  return { bytes, ext }
}

/**
 * An SVG as a `data:` address: a browser lets a canvas be read after drawing one with HTML in it (`foreignObject`, as
 * draw.io and Mermaid write) from such an address, and not from a `blob:` one.
 */
function svgUrl(bytes: ArrayBuffer): string {
  const b = new Uint8Array(bytes)
  let s = ''
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000))
  return `data:image/svg+xml;base64,${btoa(s)}`
}

/** `file` drawn and read back; `svgAt`: it is an SVG, loaded from there */
async function draw(file: Blob, svgAt: string | null): Promise<OfficePicture | null> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') return null
  const svg = svgAt !== null
  const url = svgAt ?? URL.createObjectURL(file)
  try {
    const img = new Image()
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve()
      img.onerror = () => reject(new Error('not a picture'))
      img.src = url
    })
    const w = img.naturalWidth || 300
    const h = img.naturalHeight || 150
    const long = Math.max(w, h)
    const k = (svg ? svgSide(long) : Math.min(long, MOST_SIDE)) / long
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(w * k))
    canvas.height = Math.max(1, Math.round(h * k))
    const g = canvas.getContext('2d')
    if (!g) return null
    g.drawImage(img, 0, 0, canvas.width, canvas.height)
    const type = !svg && opaque(g.getImageData(0, 0, canvas.width, canvas.height).data) ? 'image/jpeg' : 'image/png'
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.92))
    if (!blob || blob.type !== type) return null
    return { bytes: await blob.arrayBuffer(), ext: type === 'image/jpeg' ? 'jpg' : 'png' }
  } finally {
    if (!svg) URL.revokeObjectURL(url)
  }
}

/** whether every pixel of RGBA `data` is solid */
function opaque(data: Uint8ClampedArray): boolean {
  for (let i = 3; i < data.length; i += 4) if (data[i] !== 255) return false
  return true
}
