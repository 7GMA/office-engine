/**
 * An embedded chart ([MS-XLS] 2.1.7.20.1, the chart sheet substream inside a worksheet's) → a DrawingML chart part:
 * column and bar charts, with their series, categories, title, legend and axes. A chart holding any other kind of
 * chart group (lines, a pie, 3D…) gives none.
 */
import { escAttr, escText } from '../../raw'
import { R, str8At } from './biff'
import { formulaText, type FormulaEnv } from './formula'
import type { Font, Palette } from './styles'

/** chart record ids */
const C = {
  Chart: 0x1002,
  Series: 0x1003,
  DataFormat: 0x1006,
  LineFormat: 0x1007,
  AreaFormat: 0x100a,
  SeriesText: 0x100d,
  ChartFormat: 0x1014,
  Legend: 0x1015,
  Bar: 0x1017,
  Axis: 0x101d,
  Tick: 0x101e,
  ValueRange: 0x101f,
  CatSerRange: 0x1020,
  AxisLine: 0x1021,
  Text: 0x1025,
  FontX: 0x1026,
  ObjectLink: 0x1027,
  Frame: 0x1032,
  Begin: 0x1033,
  End: 0x1034,
  PlotArea: 0x1035,
  Chart3d: 0x103a,
  AxisParent: 0x1041,
  ShtProps: 0x1044,
  SerToCrt: 0x1045,
  SerParent: 0x104a,
  IFmt: 0x104e,
  BRAI: 0x1051,
  AxcExt: 0x1062,
  SIIndex: 0x1065,
  GelFrame: 0x1066,
} as const

/** the records that say what a chart group draws: bar, line, pie, area, scatter, surface, radar, filled radar */
const KINDS: number[] = [C.Bar, 0x1018, 0x1019, 0x101a, 0x101b, 0x103f, 0x103e, 0x1040]

/** as many chart groups and series as a chart of Excel's has */
const MAX_GROUPS = 10
const MAX_SERIES = 255

export interface ChartEnv {
  formulas: FormulaEnv
  palette: Palette
  font(index: number): Font | undefined
  /** a number format's code */
  format(id: number): string | undefined
}

/** a record and the records between the Begin and End after it */
interface Node {
  type: number
  b: Uint8Array
  kids: Node[]
}

const u16 = (b: Uint8Array, o: number) => (o + 1 < b.length ? b[o] | (b[o + 1] << 8) : 0)
const i16 = (b: Uint8Array, o: number) => (u16(b, o) << 16) >> 16
const u32 = (b: Uint8Array, o: number) => (u16(b, o) + u16(b, o + 2) * 0x10000) >>> 0
const f64 = (b: Uint8Array, o: number) => (o + 8 <= b.length ? new DataView(b.buffer, b.byteOffset + o, 8).getFloat64(0, true) : 0)
const kid = (n: Node | undefined, type: number) => n?.kids.find((k) => k.type === type)
const kids = (n: Node | undefined, type: number) => n?.kids.filter((k) => k.type === type) ?? []

/** the chart's records as a tree, from its BOF at `pos` to its EOF */
function readTree(data: Uint8Array, pos: number): Node {
  const root: Node = { type: R.BOF, b: data.subarray(pos + 4, pos + 4), kids: [] }
  const open = [root]
  pos += 4 + u16(data, pos + 2)
  while (pos + 4 <= data.length) {
    const type = u16(data, pos)
    const end = pos + 4 + u16(data, pos + 2)
    const top = open[open.length - 1]
    if (type === R.EOF) break
    if (type === C.Begin) open.push(top.kids[top.kids.length - 1] ?? top)
    else if (type === C.End) {
      if (open.length > 1) open.pop()
    } else top.kids.push({ type, b: data.subarray(pos + 4, end), kids: [] })
    pos = end
  }
  return root
}

/** the values saved with the chart: by kind (1 values, 2 categories) and series, [point, value] */
function readCache(root: Node): Map<string, [number, string | number][]> {
  const out = new Map<string, [number, string | number][]>()
  let kind = 0
  for (const { type, b } of root.kids) {
    if (type === C.SIIndex) kind = u16(b, 0)
    if (!kind || (type !== R.NUMBER && type !== R.LABEL)) continue
    const key = `${kind}|${u16(b, 2)}`
    const list = out.get(key) ?? []
    list.push([u16(b, 0), type === R.NUMBER ? f64(b, 6) : str8At(b, 8, u16(b, 6)).text])
    out.set(key, list)
  }
  return out
}

const val = (tag: string, v: string | number) => `<c:${tag} val="${v}"/>`
const flag = (tag: string, on: boolean) => val(tag, on ? 1 : 0)
/** text without the control characters XML cannot hold */
const plain = (s: string) => escText(s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, ''))
const solid = (rgb: string) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`
const rgbAt = (b: Uint8Array, o: number) => [b[o], b[o + 1], b[o + 2]].map((x) => (x ?? 0).toString(16).padStart(2, '0')).join('').toUpperCase()

/** a GelFrame's solid fill color: the full color Excel 2007+ writes next to the palette's nearest one */
function gelColor(b: Uint8Array | undefined): string | undefined {
  if (!b) return undefined
  let color: string | undefined
  for (let i = 0, n = u16(b, 0) >> 4; i < n && 8 + i * 6 + 6 <= b.length; i++) {
    const at = 8 + i * 6
    const id = u16(b, at) & 0x3fff
    if (id === 0x0180 && u32(b, at + 2)) return undefined
    // (a scheme or system color has other flags)
    if (id === 0x0181 && !(b[at + 5] & ~2)) color = rgbAt(b, at + 2)
  }
  return color
}

const DASH = ['', 'dash', 'dot', 'dashDot', 'lgDashDotDot']

function lineXml(line: Node | undefined, auto: string): string {
  if (!line || u16(line.b, 8) & 1) return auto
  const style = u16(line.b, 4)
  if (style === 5) return '<a:ln><a:noFill/></a:ln>'
  // widths: -1 a hairline, 0 thin, 1 medium, 2 thick
  const w = [3175, 9525, 19050, 28575][i16(line.b, 6) + 1] ?? 9525
  return `<a:ln w="${w}">${solid(rgbAt(line.b, 0))}${DASH[style] ? `<a:prstDash val="${DASH[style]}"/>` : ''}</a:ln>`
}

/** c:spPr from the fill and line under a node; `fill`, `line`: what "automatic" stands for */
function shapeXml(n: Node | undefined, fill = '', line = ''): string {
  const area = kid(n, C.AreaFormat)
  if (area && !(u16(area.b, 10) & 1)) {
    const pattern = u16(area.b, 8)
    fill = pattern ? solid((pattern === 1 && gelColor(kid(n, C.GelFrame)?.b)) || rgbAt(area.b, 0)) : '<a:noFill/>'
  }
  const x = fill + lineXml(kid(n, C.LineFormat), line)
  return x ? `<c:spPr>${x}</c:spPr>` : ''
}

/** Writes the chart part of the chart at `pos` on sheet `sheet`; undefined for a kind not converted. */
export function chartXml(env: ChartEnv, data: Uint8Array, pos: number, sheet: number): string | undefined {
  const root = readTree(data, pos)
  const chart = kid(root, C.Chart)
  const cache = readCache(root)
  // the axis groups (primary, secondary) and their chart groups, which series name by their place in the file
  const parents = kids(chart, C.AxisParent)
  const groups = parents.flatMap((p, set) => kids(p, C.ChartFormat).map((g) => ({ g, set, bar: kid(g, C.Bar)! })))
  if (!groups.length || groups.length > MAX_GROUPS || groups.some(({ g, bar }) => !bar || kid(g, C.Chart3d) || g.kids.some((k) => k !== bar && KINDS.includes(k.type)))) return undefined

  /** the record with a text's own color and rotation: a Text itself, or an axis' Tick */
  const ownOf = (n: Node | undefined) => (n?.type === C.Text ? n.b : kid(n, C.Tick)?.b)
  /** the color where it is not automatic (the font's counts then) */
  const ownColor = (n: Node | undefined) => {
    const b = ownOf(n)
    return b && b.length > 25 && !(u16(b, 24) & 1) ? rgbAt(b, 4) : undefined
  }
  /** <a:bodyPr> with the text's rotation: 1 to 90 degrees turn left, 91 to 180 turn right, 255 stacks the letters */
  const bodyPr = (n: Node | undefined) => {
    const b = ownOf(n)
    const at = n?.type === C.Text ? 30 : 28
    if (!b || b.length < at + 2) return '<a:bodyPr/>'
    // (Excel goes by the angle whether or not fAutoRotate is set; 0 is written so that it does not turn the text itself)
    const turn = u16(b, at)
    if (turn === 255) return '<a:bodyPr vert="wordArtVert"/>'
    return turn <= 180 ? `<a:bodyPr rot="${(turn > 90 ? turn - 90 : -turn) * 60000 || 0}" vert="horz"/>` : '<a:bodyPr/>'
  }
  /** the attributes and color of a font, as run properties `tag` */
  const runXml = (tag: string, n: Node | undefined) => {
    const f = kid(n, C.FontX) ? env.font(u16(kid(n, C.FontX)!.b, 0)) : undefined
    const rgb = ownColor(n) ?? (f && env.palette.rgb(f.color))
    const attrs = f ? ` sz="${Math.min(400000, Math.max(100, f.height * 5))}" b="${f.weight >= 600 ? 1 : 0}" i="${f.italic ? 1 : 0}"` : ''
    return `<a:${tag}${attrs}>${rgb ? solid(rgb) : ''}</a:${tag}>`
  }
  const textLook = (n: Node | undefined) =>
    kid(n, C.FontX) || ownColor(n) || bodyPr(n) !== '<a:bodyPr/>' ? `<c:txPr>${bodyPr(n)}<a:lstStyle/><a:p><a:pPr>${runXml('defRPr', n)}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>` : ''

  const textOf = (n: Node | undefined) => {
    const b = kid(n, C.SeriesText)?.b
    return b && b.length > 3 ? str8At(b, 3, b[2]).text : ''
  }
  /** the title linked to `target`: 1 the chart, 2 the value axis, 3 the category axis */
  const titleXml = (at: Node | undefined, target: number) => {
    const n = kids(at, C.Text).find((t) => u16(kid(t, C.ObjectLink)?.b ?? new Uint8Array(0), 0) === target)
    // fDeleted: the user took the title away, its text may still be there
    if (!n || u16(n.b, 24) & 0x40) return ''
    const text = textOf(n)
    // a chart title without text is the one Excel makes itself (the only series' name): the XLSX side does the same
    if (!text) return target === 1 ? `<c:title><c:overlay val="0"/>${textLook(n)}</c:title>` : ''
    const paras = text.split(/\r\n|\r|\n/).map((line) => `<a:p><a:r>${runXml('rPr', n)}<a:t>${plain(line)}</a:t></a:r></a:p>`)
    return `<c:title><c:tx><c:rich>${bodyPr(n)}<a:lstStyle/>${paras.join('')}</c:rich></c:tx><c:overlay val="0"/></c:title>`
  }

  /** the cells a series part comes from: 0 its name, 1 values, 2 categories */
  const refOf = (ser: Node, part: number): string | undefined => {
    const b = kids(ser, C.BRAI).find((n) => n.b[0] === part)?.b
    if (!b || b[1] !== 2 || !u16(b, 6)) return undefined
    try {
      const ref = formulaText(env.formulas, b.subarray(8, 8 + u16(b, 6)), undefined, 0, 0, false, sheet)
      if (ref.includes('#REF!')) return undefined
      // Excel drops a reference to a name of the workbook without this prefix
      return ref.includes('!') ? ref : `[0]!${ref}`
    } catch {
      // another workbook's cells: the values saved with the chart
      return undefined
    }
  }
  /** a series' values or categories: the cells, or the values saved with the chart where there are none to name */
  const dataXml = (ser: Node, index: number, part: 1 | 2): string => {
    const tag = part === 1 ? 'val' : 'cat'
    const ref = refOf(ser, part)
    const points = cache.get(`${part}|${index}`) ?? []
    const numbers = points.every(([, v]) => typeof v === 'number' && Number.isFinite(v))
    const count = points.reduce((n, [i]) => Math.max(n, i + 1), 0)
    const body = val('ptCount', count) + points.map(([i, v]) => `<c:pt idx="${i}"><c:v>${plain(String(v))}</c:v></c:pt>`).join('')
    const code = '<c:formatCode>General</c:formatCode>'
    if (ref) {
      // the kind of the categories: 1 numbers, 3 text
      const kind = part === 1 || u16(ser.b, 0) === 1 ? 'num' : 'str'
      // the saved values go with the reference: they are drawn where the cells cannot be read (a defined name)
      const saved = points.length && (kind === 'str' || numbers) ? `<c:${kind}Cache>${kind === 'num' ? code : ''}${body}</c:${kind}Cache>` : ''
      return `<c:${tag}><c:${kind}Ref><c:f>${escText(ref)}</c:f>${saved}</c:${kind}Ref></c:${tag}>`
    }
    if (!points.length || (part === 1 && !numbers)) return ''
    const lit = numbers ? 'numLit' : 'strLit'
    return `<c:${tag}><c:${lit}>${body}</c:${lit}></c:${tag}>`
  }

  const wholeOf = (ser: Node) => kids(ser, C.DataFormat).find((f) => u16(f.b, 0) === 0xffff)
  // yi is the plot order; iss, which Excel permutes on its own, only picks the automatic format (POI's external_name.xls)
  const orderOf = (ser: Node, index: number) => {
    const whole = wholeOf(ser)
    return whole ? u16(whole.b, 2) : index
  }

  const seriesXml = (ser: Node, index: number, varied: boolean): string => {
    const formats = kids(ser, C.DataFormat)
    const whole = wholeOf(ser)
    const order = orderOf(ser, index)
    // automatic series colors go through the palette from its chart fills: 24 to 63, then 8 to 23; outlined in black.
    // With colors varied by point none is written, or the series would be drawn in one color
    const at = (whole ? u16(whole.b, 4) : index) % 56
    const auto = varied ? '' : solid(env.palette.colors[at < 40 ? 24 + at : at - 32])
    const look = (f: Node | undefined) => shapeXml(f, auto, `<a:ln w="9525">${solid('000000')}</a:ln>`)
    const name = refOf(ser, 0)
    const text = textOf(ser)
    const saved = text ? `<c:strCache>${val('ptCount', 1)}<c:pt idx="0"><c:v>${plain(text)}</c:v></c:pt></c:strCache>` : ''
    const tx = name ? `<c:strRef><c:f>${escText(name)}</c:f>${saved}</c:strRef>` : text ? `<c:v>${plain(text)}</c:v>` : ''
    const points = formats
      .filter((f) => f !== whole && kid(f, C.AreaFormat))
      .map((f) => `<c:dPt>${val('idx', u16(f.b, 0))}${flag('invertIfNegative', false)}${val('bubble3D', 0)}${look(f)}</c:dPt>`)
    return (
      `<c:ser>${val('idx', index)}${val('order', order)}${tx ? `<c:tx>${tx}</c:tx>` : ''}${look(whole)}` +
      `${flag('invertIfNegative', !!(u16(kid(whole, C.AreaFormat)?.b ?? new Uint8Array(0), 10) & 2))}${points.join('')}${dataXml(ser, index, 2)}${dataXml(ser, index, 1)}</c:ser>`
    )
  }
  const series = kids(chart, C.Series)
    .slice(0, MAX_SERIES)
    .map((ser, index) => ({ ser, index, group: u16(kid(ser, C.SerToCrt)?.b ?? new Uint8Array(0), 0) }))
    // trend lines and error bars are series of their own, tied to the one they belong to
    .filter(({ ser }) => !kid(ser, C.SerParent))

  const axId = (set: number, value: boolean) => set * 2 + (value ? 2 : 1)
  const used = new Set<number>()
  const plots = groups.map(({ g, set, bar }, k) => {
    const mine = series.filter((s) => s.group === k)
    if (!mine.length) return ''
    used.add(set)
    const f = u16(bar.b, 4)
    const varied = !!(u16(g.b, 16) & 1)
    // the XLSX side draws series in the order of the elements
    mine.sort((a, b) => orderOf(a.ser, a.index) - orderOf(b.ser, b.index))
    return (
      `<c:barChart>${val('barDir', f & 1 ? 'bar' : 'col')}${val('grouping', f & 4 ? 'percentStacked' : f & 2 ? 'stacked' : 'clustered')}${flag('varyColors', varied)}` +
      `${mine.map((s) => seriesXml(s.ser, s.index, varied)).join('')}${val('gapWidth', Math.min(500, u16(bar.b, 2)))}` +
      // (the overlap has the opposite sign of DrawingML's: stacked charts Excel saved have -100 here, as in Apache POI's
      // external_name.xls and 50939.xls, though the table in [MS-XLS] 2.4.15 reads the other way)
      `${val('overlap', Math.max(-100, Math.min(100, -i16(bar.b, 0))) || 0)}${val('axId', axId(set, false))}${val('axId', axId(set, true))}</c:barChart>`
    )
  })
  if (!used.size) return undefined

  const TICKS = ['none', 'in', 'out', 'cross']
  const LABELS = ['none', 'low', 'high', 'nextTo']
  const axisXml = (set: number, value: boolean): string => {
    const parent = parents[set]
    const find = (type: number) => kids(parent, C.Axis).find((a) => u16(a.b, 0) === type)
    const ax = find(value ? 1 : 0)
    const range = kid(find(1), C.ValueRange)?.b
    const cats = kid(find(0), C.CatSerRange)?.b
    const rf = range ? u16(range, 40) : 0x1f
    const cf = cats ? u16(cats, 6) : 1
    const ext = kid(find(0), C.AxcExt)?.b
    const log = !!(rf & 0x20)
    // a logarithmic axis has its bounds as exponents (not checked on a file Excel made: none was found with one)
    const num = (tag: string, i: number) => {
      const v = log ? 10 ** f64(range!, i * 8) : f64(range!, i * 8)
      // a unit must be above 0
      return Number.isFinite(v) && !(tag.endsWith('Unit') && v <= 0) ? val(tag, v) : ''
    }
    // the lines of the axis: 0 its own, 1 major gridlines, each before its format
    const line = (id: number) => {
      const at = ax?.kids.findIndex((n) => n.type === C.AxisLine && u16(n.b, 0) === id) ?? -1
      return at < 0 ? undefined : ax!.kids[at + 1]?.type === C.LineFormat ? ax!.kids[at + 1] : undefined
    }
    const own = line(0)
    // fAxisOn off means no axis at all: an axis whose line is "None" but still has labels keeps the bit on (POI's external_name.xls)
    const deleted = !ax || (!!own && !(u16(own.b, 8) & 4))
    const grid = line(1)
    const tick = kid(ax, C.Tick)?.b
    const across = !!(u16(groups.find((g) => g.set === set)!.bar.b, 4) & 1)
    const side = value !== across ? (set ? 'r' : 'l') : set ? 't' : 'b'
    const scaling = value
      ? (log ? val('logBase', 10) : '') + val('orientation', rf & 0x40 ? 'maxMin' : 'minMax') + (rf & 2 ? '' : num('max', 1)) + (rf & 1 ? '' : num('min', 0))
      : val('orientation', cf & 4 ? 'maxMin' : 'minMax')
    // where this axis crosses the other one is with the other one
    const crosses = value
      ? cf & 2 ? val('crosses', 'max') : cats && u16(cats, 0) > 1 ? val('crossesAt', u16(cats, 0)) : val('crosses', 'autoZero')
      : rf & 0x80 ? val('crosses', 'max') : rf & 0x10 ? val('crosses', 'autoZero') : num('crossesAt', 4)
    const fmt = kid(ax, C.IFmt)
    const format = fmt && env.format(u16(fmt.b, 0))
    // Excel's limit; a longer one, written into every chart that names it, would make a small file huge
    const code = format && format.length <= 255 ? format : undefined
    const lineShape = own ? `<c:spPr>${lineXml(own, '')}</c:spPr>` : ''
    const skip = (tag: string, n: number) => (n > 1 ? val(tag, n) : '')
    return (
      `<c:${value ? 'valAx' : 'catAx'}>${val('axId', axId(set, value))}<c:scaling>${scaling}</c:scaling>${flag('delete', deleted)}${val('axPos', side)}` +
      (grid ? `<c:majorGridlines><c:spPr>${lineXml(grid, '')}</c:spPr></c:majorGridlines>` : '') +
      (deleted ? '' : titleXml(parent, value ? 2 : 3)) +
      `<c:numFmt formatCode="${escAttr(code ?? 'General')}" sourceLinked="${code ? 0 : 1}"/>` +
      val('majorTickMark', TICKS[tick?.[0] ?? 2] ?? 'out') + val('minorTickMark', TICKS[tick?.[1] ?? 0] ?? 'none') + val('tickLblPos', LABELS[tick?.[2] ?? 3] ?? 'nextTo') +
      lineShape + textLook(ax) + val('crossAx', axId(set, !value)) + crosses +
      (value
        ? val('crossBetween', cf & 1 ? 'between' : 'midCat') + (rf & 4 ? '' : num('majorUnit', 2)) + (rf & 8 ? '' : num('minorUnit', 3))
        : // without fAutoDate Excel must not turn a text axis of dates into a date axis (bars one day wide)
          flag('auto', !ext || !!(u16(ext, 16) & 0x80)) + val('lblAlgn', 'ctr') + val('lblOffset', 100) + (cats ? skip('tickLblSkip', u16(cats, 2)) + skip('tickMarkSkip', u16(cats, 4)) : '') + val('noMultiLvlLbl', 0)) +
      `</c:${value ? 'valAx' : 'catAx'}>`
    )
  }

  const legend = groups.map(({ g }) => kid(g, C.Legend)).find(Boolean)
  // [MS-XLS] 2.4.152 says to ignore byte 16 and the place (for Pos and CrtLayout12), but Excel writes them (POI's
  // 34775.xls, SimpleChart.xls), and in florida_data.ashx.xls CrtLayout12 says right for a legend at the top
  const legendXml = (l: Node) => {
    let pos = ['b', 'tr', 't', 'r', 'l'][l.b[16]]
    if (!pos) {
      // placed freely, as Excel 2007+ writes every legend: the edge it is nearest to (in 1/4000 of the chart)
      const [x, y, w, h] = [0, 4, 8, 12].map((o) => u32(l.b, o))
      const gaps: [string, number][] = [['r', 4000 - x - w], ['l', x], ['t', y], ['b', 4000 - y - h]]
      pos = gaps.reduce((a, b) => (b[1] < a[1] ? b : a))[0]
    }
    return `<c:legend>${val('legendPos', pos)}${val('overlay', 0)}${shapeXml(kid(l, C.Frame))}${textLook(kid(l, C.Text))}</c:legend>`
  }

  const title = titleXml(chart, 1)
  const props = kid(chart, C.ShtProps)?.b
  // the plot area's frame follows its PlotArea record
  const plotAt = parents[0].kids.findIndex((n) => n.type === C.PlotArea)
  const plotFrame = plotAt < 0 ? undefined : parents[0].kids.slice(plotAt).find((n) => n.type === C.Frame)
  const sets = [...used].sort()
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `${val('roundedCorners', 0)}<c:chart>${title}${flag('autoTitleDeleted', !title)}<c:plotArea><c:layout/>${plots.join('')}${sets.map((s) => axisXml(s, false) + axisXml(s, true)).join('')}${shapeXml(plotFrame)}</c:plotArea>` +
    `${legend ? legendXml(legend) : ''}${flag('plotVisOnly', !props || !!(u16(props, 0) & 2))}${val('dispBlanksAs', ['gap', 'zero', 'span'][props?.[2] ?? 0] ?? 'gap')}</c:chart>` +
    `${shapeXml(kid(chart, C.Frame), solid('FFFFFF'))}</c:chartSpace>`
  )
}
