/**
 * OfficeArt shape properties ([MS-ODRAW]): the property tables (FOPT) that describe a shape in the binary formats of
 * Word and PowerPoint, and by their names in RTF; colors (OfficeArtCOLORREF). Every converter fills this one
 * description of a shape, and the same functions write it as DrawingML.
 */
/** property ids */
export const P = {
  rotation: 0x0004,
  lTxid: 0x0080,
  dxTextLeft: 0x0081,
  dyTextTop: 0x0082,
  dxTextRight: 0x0083,
  dyTextBottom: 0x0084,
  wrapText: 0x0085,
  anchorText: 0x0087,
  txflTextFlow: 0x0088,
  textBooleans: 0x00bf,
  gtextUNICODE: 0x00c0,
  gtextFont: 0x00c5,
  cropFromTop: 0x0100,
  cropFromBottom: 0x0101,
  cropFromLeft: 0x0102,
  cropFromRight: 0x0103,
  pib: 0x0104,
  pictureContrast: 0x0108,
  pictureBrightness: 0x0109,
  pictureBooleans: 0x013f,
  geoLeft: 0x0140,
  geoTop: 0x0141,
  geoRight: 0x0142,
  geoBottom: 0x0143,
  pVertices: 0x0145,
  pSegmentInfo: 0x0146,
  adjustValue: 0x0147,
  fillType: 0x0180,
  fillColor: 0x0181,
  fillOpacity: 0x0182,
  fillBackColor: 0x0183,
  fillBackOpacity: 0x0184,
  fillBlip: 0x0186,
  fillAngle: 0x018b,
  fillFocus: 0x018c,
  fillToLeft: 0x018d,
  fillToTop: 0x018e,
  fillToRight: 0x018f,
  fillToBottom: 0x0190,
  fillShadeColors: 0x0197,
  fillBooleans: 0x01bf,
  lineColor: 0x01c0,
  lineOpacity: 0x01c1,
  lineBackColor: 0x01c2,
  lineWidth: 0x01cb,
  lineStyle: 0x01cd,
  lineDashing: 0x01ce,
  lineStartArrowhead: 0x01d0,
  lineEndArrowhead: 0x01d1,
  lineStartArrowWidth: 0x01d2,
  lineStartArrowLength: 0x01d3,
  lineEndArrowWidth: 0x01d4,
  lineEndArrowLength: 0x01d5,
  lineBooleans: 0x01ff,
  hspMaster: 0x0301,
  posh: 0x038f,
  posrelh: 0x0390,
  posv: 0x0391,
  posrelv: 0x0392,
  pctHR: 0x0393,
  alignHR: 0x0394,
  dxHeightHR: 0x0395,
  dxWidthHR: 0x0396,
  shapeName: 0x0380,
  description: 0x0381,
  groupBooleans: 0x03bf,
  layoutBooleans: 0x053f,
} as const

/** properties whose complex data is an IMsoArray (its stored length may leave out the 6-byte header) */
const ARRAYS = new Set([0x0145, 0x0146, 0x0151, 0x0153, 0x0154, 0x0155, 0x0156, 0x0157, 0x0158, 0x0197, 0x01cf, 0x0383])

export interface Prop {
  value: number
  complex?: Uint8Array
}

/** an OfficeArtFOPT record: its number of properties (the record's instance), its length and its bytes */
export interface FoptSource {
  inst: number
  len: number
  u16(o: number): number
  i16(o: number): number
  u32(o: number): number
  bytes(o: number, n: number): Uint8Array
}

/** a set of boolean properties: the last one of its group of 64 ids */
const isBooleans = (pid: number) => (pid & 0x3f) === 0x3f

/**
 * reads an OfficeArtFOPT (or secondary / tertiary FOPT) into a property map. The first table that sets a property
 * wins; with `merge`, the bits of a boolean set that more than one table holds are put together (Word writes some
 * bits of a set into the first table and others into the tertiary one).
 */
export function readFopt(r: FoptSource, into = new Map<number, Prop>(), merge = false): Map<number, Prop> {
  const n = Math.min(r.inst, Math.floor(r.len / 6))
  let c = n * 6
  for (let i = 0; i < n; i++) {
    const opid = r.u16(i * 6)
    const op = r.u32(i * 6 + 2)
    const pid = opid & 0x3fff
    const p: Prop = { value: op }
    if (opid & 0x8000) {
      let size = op
      if (ARRAYS.has(pid) && size && c + 6 <= r.len) {
        const elems = r.u16(c)
        const raw = r.i16(c + 4)
        const elem = raw < 0 ? -raw >> 2 : raw
        if (elems * elem === size) size += 6
      }
      size = Math.max(0, Math.min(size, r.len - c))
      p.complex = r.bytes(c, size)
      c += size
    }
    const had = into.get(pid)
    if (!had) into.set(pid, p)
    else if (merge && isBooleans(pid)) into.set(pid, { value: (had.value | p.value) >>> 0 })
  }
  return into
}

/** A shape's properties, falling back to its master shape's (placeholders and shapes that follow a master shape). */
export class Props {
  constructor(
    readonly own: Map<number, Prop>,
    readonly master?: Props,
    private depth = 0,
  ) {}

  has(pid: number): boolean {
    return this.own.has(pid) || (this.depth < 4 && !!this.master?.has(pid))
  }

  get(pid: number): number | undefined {
    const p = this.own.get(pid)
    if (p) return p.value
    return this.depth < 4 ? this.master?.get(pid) : undefined
  }

  num(pid: number, def: number): number {
    return this.get(pid) ?? def
  }

  /** signed 32-bit */
  int(pid: number, def: number): number {
    const v = this.get(pid)
    return v === undefined ? def : v | 0
  }

  /** a 16.16 fixed-point value */
  fixed(pid: number, def: number): number {
    const v = this.get(pid)
    return v === undefined ? def : (v | 0) / 65536
  }

  complex(pid: number): Uint8Array | undefined {
    const p = this.own.get(pid)
    if (p) return p.complex
    return this.depth < 4 ? this.master?.complex(pid) : undefined
  }

  /** a UTF-16 string property */
  str(pid: number): string | undefined {
    const b = this.complex(pid)
    if (!b) return undefined
    let s = ''
    for (let i = 0; i + 1 < b.length; i += 2) {
      const ch = b[i] | (b[i + 1] << 8)
      if (!ch) break
      s += String.fromCharCode(ch)
    }
    return s
  }

  /**
   * A bit of a boolean property set: bit `bit` with its "use" bit at `bit + 16`. Writers that set no use bits at
   * all store plain values.
   */
  flag(pid: number, bit: number, def: boolean): boolean {
    const p = this.own.get(pid)
    if (p) {
      const v = p.value
      if (!(v >>> 16)) return !!(v & (1 << bit))
      if (v & (1 << (bit + 16))) return !!(v & (1 << bit))
    }
    return this.depth < 4 && this.master ? this.master.flag(pid, bit, def) : def
  }

  /** these properties over a master shape's */
  over(master: Props | undefined): Props {
    return new Props(this.own, master, this.depth + 1)
  }
}

/** an IMsoArray: its elements as byte slices */
export function msoArray(b: Uint8Array | undefined): Uint8Array[] {
  if (!b || b.length < 6) return []
  const n = b[0] | (b[1] << 8)
  const raw = ((b[4] | (b[5] << 8)) << 16) >> 16
  const size = raw < 0 ? -raw >> 2 : raw
  if (!size) return []
  const out: Uint8Array[] = []
  for (let i = 0; i < n && 6 + (i + 1) * size <= b.length; i++) out.push(b.subarray(6 + i * size, 6 + (i + 1) * size))
  return out
}

// ---------------------------------------------------------------- colors

const hex2 = (n: number) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0').toUpperCase()
export const rgbHex = (r: number, g: number, b: number) => hex2(r) + hex2(g) + hex2(b)

/** Windows system colors (GetSysColor indexes) */
const SYS: Record<number, string> = {
  0: 'C0C0C0', 1: '008080', 2: '000080', 3: '808080', 4: 'C0C0C0', 5: 'FFFFFF', 6: '000000', 7: '000000', 8: '000000', 9: 'FFFFFF',
  10: 'C0C0C0', 11: 'C0C0C0', 12: '808080', 13: '000080', 14: 'FFFFFF', 15: 'C0C0C0', 16: '808080', 17: '808080', 18: '000000',
  19: 'C0C0C0', 20: 'FFFFFF', 21: '000000', 22: 'DFDFDF', 23: '000000', 24: 'FFFFE1',
}

/** colors a scheme-relative color can refer to (the shape's own fill and line colors) */
export interface ColorCtx {
  /** the slide's color scheme: background, text, shadow, title, fill, accent, hyperlink, followed hyperlink */
  scheme: string[]
  fill?: string
  line?: string
  fillBack?: string
  lineBack?: string
  shadow?: string
}

/** OfficeArtCOLORREF → RRGGBB */
export function colorRef(v: number | undefined, ctx: ColorCtx): string | undefined {
  if (v === undefined) return undefined
  const r = v & 0xff
  const g = (v >>> 8) & 0xff
  const b = (v >>> 16) & 0xff
  const flags = v >>> 24
  if (flags & 0x08) return ctx.scheme[r] ?? ctx.scheme[1]
  if (flags & 0x10) {
    // a system or shape-relative color, modified
    const idx = v & 0xffff
    let base: string | undefined
    if (r >= 0xf0) {
      base = [ctx.fill, ctx.line ?? ctx.fill, ctx.line, ctx.shadow, ctx.fill, ctx.fillBack, ctx.lineBack, ctx.fill ?? ctx.line][r - 0xf0]
      base ??= r === 0xf2 || r === 0xf1 ? '000000' : 'FFFFFF'
    } else base = SYS[idx & 0xff] ?? '000000'
    return modify(base, g, b)
  }
  return rgbHex(r, g, b)
}

/** sysIndex color functions: darken, lighten, add / subtract gray, threshold; invert */
function modify(base: string, param: number, fn: number): string {
  const c = [0, 2, 4].map((i) => parseInt(base.slice(i, i + 2), 16))
  const out = c.map((x) => {
    switch (fn & 0x0f) {
      case 1:
        return (x * param) / 255
      case 2:
        return 255 - ((255 - x) * param) / 255
      case 3:
        return x + param
      case 4:
        return x - param
      case 5:
        return param - x
      case 6:
        return x < param ? 0 : 255
      default:
        return x
    }
  })
  const inv = out.map((x) => (fn & 0x20 ? 255 - x : fn & 0x40 ? x ^ 0x80 : x))
  return rgbHex(inv[0], inv[1], inv[2])
}
