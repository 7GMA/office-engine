/** A shape's properties → the DrawingML both Word and PowerPoint use: frame, fill, line, crop, text direction. */
import { colorRef, P, type ColorCtx, type Props } from './props'

/** the turn of a shape in degrees, clockwise (0 ≤ rot < 360) */
export function rotationOf(p: Props): number {
  let rot = p.fixed(P.rotation, 0) % 360
  if (rot < 0) rot += 360
  return Number.isFinite(rot) ? rot : 0
}

/** turned by 45-135 or 225-315 degrees, the anchor holds the turned box: the frame's width and height swap */
export function turned(rot: number): boolean {
  const quadrant = Math.floor((rot + 45) / 90) % 4
  return quadrant === 1 || quadrant === 3
}

export interface Frame {
  /** EMU */
  x: number
  y: number
  cx: number
  cy: number
  /** degrees, clockwise */
  rot?: number
  flipH?: boolean
  flipV?: boolean
}

/** a:xfrm; `child`: the coordinate space of a group's children */
export function xfrmXml(f: Frame, child?: { x: number; y: number; cx: number; cy: number }): string {
  const rot = Math.round((f.rot ?? 0) * 60000) % 21600000
  const attrs = (rot ? ` rot="${rot}"` : '') + (f.flipH ? ' flipH="1"' : '') + (f.flipV ? ' flipV="1"' : '')
  const ch = child ? `<a:chOff x="${child.x}" y="${child.y}"/><a:chExt cx="${child.cx}" cy="${child.cy}"/>` : ''
  return `<a:xfrm${attrs}><a:off x="${f.x}" y="${f.y}"/><a:ext cx="${f.cx}" cy="${f.cy}"/>${ch}</a:xfrm>`
}

export const srgb = (c: string, alpha?: number) => `<a:srgbClr val="${c}"${alpha !== undefined && alpha < 1 ? `><a:alpha val="${Math.round(Math.max(0, alpha) * 100000)}"/></a:srgbClr>` : '/>'}`
export const solid = (c: string, alpha?: number) => `<a:solidFill>${srgb(c, alpha)}</a:solidFill>`

/**
 * DrawingML fill of a shape (undefined: not filled). `image` relates the picture of a picture fill (or the bitmap of
 * a pattern) to the part and gives the relationship id; without one, such a fill is its color.
 */
export function fillXml(p: Props, ctx: ColorCtx, image?: () => string): string | undefined {
  if (!p.flag(P.fillBooleans, 4, true)) return undefined
  const color = ctx.fill ?? 'FFFFFF'
  const alpha = p.fixed(P.fillOpacity, 1)
  const type = p.num(P.fillType, 0)
  switch (type) {
    case 1:
    case 2:
    case 3: {
      if (!image) return solid(color, alpha)
      const tile = type === 3 ? '<a:stretch><a:fillRect/></a:stretch>' : '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'
      return `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${image()}"/><a:srcRect/>${tile}</a:blipFill>`
    }
    case 4:
    case 5:
    case 6:
    case 7:
    case 8:
      return gradient(p, ctx, type)
    case 9:
      return undefined
    default:
      return solid(color, alpha)
  }
}

/** shaded fills: a linear gradient along the fill angle, or from the center (the focus says where the fill color sits) */
function gradient(p: Props, ctx: ColorCtx, type: number): string {
  const a = ctx.fill ?? 'FFFFFF'
  const b = ctx.fillBack ?? 'FFFFFF'
  const alphaA = p.fixed(P.fillOpacity, 1)
  const alphaB = p.fixed(P.fillBackOpacity, 1)
  let focus = p.int(P.fillFocus, 0)
  let [fill, back, fa, ba] = [a, b, alphaA, alphaB]
  if (focus < 0) {
    focus = -focus
    ;[fill, back, fa, ba] = [back, fill, ba, fa]
  }
  const gs = (pos: number, c: string, al: number) => `<a:gs pos="${pos}">${srgb(c, al)}</a:gs>`
  // preset shade colors (positions along the gradient)
  const shades = (p.complex(P.fillShadeColors) && shadeStops(p.complex(P.fillShadeColors)!, ctx)) || undefined
  if (type === 5 || type === 6) {
    const stops = focus >= 50 ? gs(0, fill, fa) + gs(100000, back, ba) : gs(0, back, ba) + gs(100000, fill, fa)
    return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst><a:path path="${type === 6 ? 'shape' : 'rect'}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>`
  }
  let angle = p.fixed(P.fillAngle, 0)
  if (angle < 0) angle += 180
  const ang = Math.round((((270 + angle) % 360) + 360) % 360) * 60000
  let stops: string
  if (shades && shades.length > 1) stops = shades.map(([pos, c]) => gs(Math.round(pos * 100000), c, 1)).join('')
  else if (focus > 40 && focus < 60) stops = gs(0, back, ba) + gs(50000, fill, fa) + gs(100000, back, ba)
  else if (focus >= 50) stops = gs(0, back, ba) + gs(100000, fill, fa)
  else stops = gs(0, fill, fa) + gs(100000, back, ba)
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst><a:lin ang="${ang}" scaled="1"/></a:gradFill>`
}

/** fillShadeColors: [position 0-1, color] pairs */
function shadeStops(b: Uint8Array, ctx: ColorCtx): [number, string][] | undefined {
  if (b.length < 6) return undefined
  const n = b[0] | (b[1] << 8)
  const size = b[4] | (b[5] << 8)
  if (size !== 8) return undefined
  const out: [number, string][] = []
  for (let i = 0; i < n && 6 + (i + 1) * 8 <= b.length; i++) {
    const k = 6 + i * 8
    const v = (b[k] | (b[k + 1] << 8) | (b[k + 2] << 16) | (b[k + 3] << 24)) >>> 0
    const pos = (b[k + 4] | (b[k + 5] << 8) | (b[k + 6] << 16) | (b[k + 7] << 24)) / 65536
    const c = colorRef(v, ctx)
    if (c) out.push([Math.max(0, Math.min(1, pos)), c])
  }
  return out.length ? out : undefined
}

const DASH = ['solid', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot']
const CMPD = ['sng', 'dbl', 'thickThin', 'thinThick', 'tri']
const ARROW = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow', 'arrow', 'arrow']
const SIZE = ['sm', 'med', 'lg']

/** a:ln of the line a shape has (whether it has one is the caller's: the default differs between shapes) */
export function lineXml(p: Props, ctx: ColorCtx): string {
  const color = ctx.line ?? '000000'
  const w = Math.max(0, Math.min(20116800, p.num(P.lineWidth, 9525)))
  const style = p.num(P.lineStyle, 0)
  const dash = DASH[p.num(P.lineDashing, 0)] ?? 'solid'
  const end = (tag: string, type: number, wp: number, lp: number) => {
    const t = ARROW[p.num(type, 0)] ?? 'none'
    if (t === 'none') return ''
    return `<a:${tag} type="${t}" w="${SIZE[p.num(wp, 1)] ?? 'med'}" len="${SIZE[p.num(lp, 1)] ?? 'med'}"/>`
  }
  return (
    `<a:ln w="${w}"${style ? ` cmpd="${CMPD[style] ?? 'sng'}"` : ''}>${solid(color, p.fixed(P.lineOpacity, 1))}<a:prstDash val="${dash}"/><a:round/>` +
    end('headEnd', P.lineStartArrowhead, P.lineStartArrowWidth, P.lineStartArrowLength) +
    end('tailEnd', P.lineEndArrowhead, P.lineEndArrowWidth, P.lineEndArrowLength) +
    '</a:ln>'
  )
}

/** a picture's line only when it is turned on explicitly */
export function lineExplicit(p: Props): boolean {
  return p.flag(P.lineBooleans, 3, false) && (p.has(P.lineBooleans) || p.has(P.lineColor))
}

/** a:srcRect of a picture's crop (16.16 fractions of the whole picture), or '' */
export function srcRectXml(p: Props): string {
  const crop = (pid: number) => Math.round(Math.max(-1, Math.min(1, p.fixed(pid, 0))) * 100000)
  const [t, b, l, r] = [crop(P.cropFromTop), crop(P.cropFromBottom), crop(P.cropFromLeft), crop(P.cropFromRight)]
  return t || b || l || r ? `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/>` : ''
}

const ANCHOR = ['t', 'ctr', 'b', 't', 'ctr', 'b', 't', 'b', 't', 'b']
const FLOW: Record<number, string> = { 1: 'vert', 2: 'vert270', 3: 'vert', 5: 'eaVert' }

/** the attributes of a text body's bodyPr: wrapping, margins, anchor and direction from the shape's text properties */
export function anchorAttrs(p: Props, wordArt = false): string {
  const ins = (pid: number, def: number) => Math.max(0, Math.min(51206400, p.int(pid, def)))
  const anchor = p.num(P.anchorText, 0)
  let a = ` wrap="${p.num(P.wrapText, 0) === 2 ? 'none' : 'square'}" lIns="${ins(P.dxTextLeft, 91440)}" tIns="${ins(P.dyTextTop, 45720)}" rIns="${ins(P.dxTextRight, 91440)}" bIns="${ins(P.dyTextBottom, 45720)}"`
  a += ` anchor="${wordArt ? 'ctr' : (ANCHOR[anchor] ?? 't')}"`
  if (anchor >= 3 && anchor <= 5) a += ' anchorCtr="1"'
  const vert = FLOW[p.num(P.txflTextFlow, 0)]
  if (vert) a += ` vert="${vert}"`
  return a
}

/** a two-color pattern bitmap (1 bit per pixel) recolored with the fill's colors, as a 24-bit .bmp */
export function patternBmp(blip: { ext: string; data: Uint8Array } | undefined, fore: string, back: string): Uint8Array | undefined {
  const b = blip?.ext === 'bmp' ? blip.data : undefined
  if (!b || b.length < 62) return undefined
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength)
  const w = dv.getInt32(18, true)
  const rawH = dv.getInt32(22, true)
  const h = Math.abs(rawH)
  if (dv.getUint16(28, true) !== 1 || w <= 0 || h <= 0 || w > 64 || h > 64) return undefined
  const lum = (k: number) => b[54 + k * 4] * 0.11 + b[55 + k * 4] * 0.59 + b[56 + k * 4] * 0.3
  // the darker palette entry is the foreground
  const foreBit = lum(0) <= lum(1) ? 0 : 1
  const rgb = (hex: string) => [parseInt(hex.slice(4, 6), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(0, 2), 16)]
  const [f, g] = [rgb(fore), rgb(back)]
  const src = dv.getUint32(10, true)
  const inStride = ((w + 31) >> 5) * 4
  const outStride = (w * 3 + 3) & ~3
  if (src + inStride * h > b.length) return undefined
  const out = new Uint8Array(54 + outStride * h)
  const ov = new DataView(out.buffer)
  out[0] = 0x42
  out[1] = 0x4d
  ov.setUint32(2, out.length, true)
  ov.setUint32(10, 54, true)
  ov.setUint32(14, 40, true)
  ov.setInt32(18, w, true)
  ov.setInt32(22, rawH, true)
  ov.setUint16(26, 1, true)
  ov.setUint16(28, 24, true)
  ov.setUint32(34, outStride * h, true)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const bit = (b[src + y * inStride + (x >> 3)] >> (7 - (x & 7))) & 1
      out.set(bit === foreBit ? f : g, 54 + y * outStride + x * 3)
    }
  }
  return out
}
