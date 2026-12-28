/**
 * What the two painters of a slide (`Slide.tsx` for the screen, `draw.ts` for pages) make of a paint the parser has
 * resolved: a path's lighter or darker fill, and a picture's recoloring.
 */
import { hexToRgb, rgbToHex } from '../color'
import { patternCover } from '../pattern'
import type { PathFill } from './geometry'
import type { Fill, PicFx } from './types'

/** a `lighten` or `darken` path: the color it is mixed with, and how much of it */
const SHADES: Record<Exclude<PathFill, 'none'>, [to: number, k: number]> = {
  lighten: [255, 0.4],
  lightenLess: [255, 0.2],
  darken: [0, 0.4],
  darkenLess: [0, 0.2],
}

/** a color of the model (`#rrggbb` or `rgba()`), its channels changed by `f`; any other text is left as it is */
function recolored(color: string, f: (rgb: [number, number, number]) => number[]): string {
  if (/^#[0-9a-f]{6}$/i.test(color)) return rgbToHex(f(hexToRgb(color)) as [number, number, number])
  const m = /^rgba\((\d+),(\d+),(\d+),([\d.]+)\)$/.exec(color)
  if (!m) return color
  const [r, g, b] = f([Number(m[1]), Number(m[2]), Number(m[3])]).map(Math.round)
  return `rgba(${r},${g},${b},${m[4]})`
}

/** the two colors of a pattern mixed as much as each covers: where a pattern cannot be drawn */
export function patternMix(fg: string, bg: string, prst: string): string {
  const k = patternCover(prst)
  if (!/^#[0-9a-f]{6}$/i.test(fg)) return fg
  const over = hexToRgb(fg)
  return recolored(bg, (c) => c.map((v, i) => v + (over[i] - v) * k))
}

/** the fill of one path of a shape: the shape's, made lighter or darker as the path says (a picture stays as it is) */
export function pathFill(fill: Fill, mode: PathFill | undefined): Fill {
  if (!mode || mode === 'none' || !Object.hasOwn(SHADES, mode)) return fill
  const [to, k] = SHADES[mode]
  const shade = (c: string) => recolored(c, (rgb) => rgb.map((v) => v + (to - v) * k))
  if (fill.t === 'solid') return { t: 'solid', c: shade(fill.c), ...(fill.patt ? { patt: { prst: fill.patt.prst, bg: shade(fill.patt.bg) } } : {}) }
  if (fill.t === 'grad') return { t: 'grad', css: fill.css.replace(/#[0-9a-f]{6}\b|rgba\([\d.,]+\)/gi, shade) }
  return fill
}

/** channel by channel `v * slope + intercept`, clamped to 0-1 */
export interface Levels {
  slope: [number, number, number]
  intercept: [number, number, number]
}

/** the weights of red, green and blue in a gray */
export const LUMA = [0.2126, 0.7152, 0.0722] as const

/**
 * A picture's recoloring as steps both painters carry out: to gray first (`gray`), then each of `levels` in turn
 * (black and white, the two tones, brightness and contrast). Undefined where its colors are as they are.
 */
export function pictureLevels(fx: PicFx | undefined): { gray: boolean; levels: Levels[] } | undefined {
  if (!fx || !(fx.gray || fx.duotone || fx.biLevel !== undefined || fx.lum)) return undefined
  const all = (slope: number, intercept: number): Levels => ({ slope: [slope, slope, slope], intercept: [intercept, intercept, intercept] })
  const levels: Levels[] = []
  if (fx.biLevel !== undefined) levels.push(all(1000, 1 - 1000 * fx.biLevel))
  if (fx.duotone) {
    const [a, b] = fx.duotone.map((c) => hexToRgb(rgbaHex(c)).map((v) => v / 255))
    levels.push({ slope: [b[0] - a[0], b[1] - a[1], b[2] - a[2]], intercept: [a[0], a[1], a[2]] })
  }
  if (fx.lum) {
    // contrast about the middle gray, then brightness towards white (or black): PowerPoint's "washout" (70 %, -70 %)
    // comes out light and faint. The curve is not one Office documents.
    const { bright, contrast } = fx.lum
    const k = contrast < 0 ? 1 + contrast : Math.min(1000, 1 / Math.max(0.001, 1 - contrast))
    const keep = 1 - Math.abs(bright)
    levels.push(all(k * keep, 0.5 * (1 - k) * keep + Math.max(0, bright)))
  }
  return { gray: !!(fx.gray || fx.duotone || fx.biLevel !== undefined), levels }
}

const rgbaHex = (c: string) => {
  const m = /^rgba\((\d+),(\d+),(\d+),/.exec(c)
  return m ? rgbToHex([Number(m[1]), Number(m[2]), Number(m[3])]) : c
}

/**
 * Where a diagram's drawing stands in its frame: at its own size where the frame has the size it was laid out for, else
 * scaled to fit, its proportions kept (text is not stretched), and centred.
 */
export function fitDiagram(el: { box: { w: number; h: number }; w: number; h: number }): { x: number; y: number; k: number } {
  const k = el.w > 0 && el.h > 0 ? Math.min(el.box.w / el.w, el.box.h / el.h) : 1
  // (a frame read back from whole EMU is the size it was)
  if (Math.abs(k - 1) < 1e-6) return { x: 0, y: 0, k: 1 }
  return { x: (el.box.w - el.w * k) / 2, y: (el.box.h - el.h * k) / 2, k }
}
