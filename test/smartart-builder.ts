/** Slides and documents with SmartArt, and the drawing saved with it, for tests. */
import { bareDocx } from './docx-builder'
import { sp, type Deck } from './pptx-delete-deck'

export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
export const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram'
export const DRAWING = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
export const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

export const xfrm = (x: number, y: number, cx: number, cy: number, tag = 'a:xfrm', attrs = '') => `<${tag}${attrs}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></${tag}>`
/** a shape of a drawing, in EMU of the frame: filled with a theme color, its text in a frame of its own */
export const node = (text: string, x: number, opts: { rot?: number; fill?: string; tx?: string } = {}) =>
  `<dsp:sp modelId="{${text}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>` +
  `<dsp:spPr>${xfrm(x, 95250, 381000, 190500, 'a:xfrm', opts.rot ? ` rot="${opts.rot}"` : '')}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>${opts.fill ?? '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'}</dsp:spPr>` +
  `<dsp:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>` +
  `<dsp:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1200"/><a:t>${text}</a:t></a:r></a:p></dsp:txBody>` +
  (opts.tx ?? xfrm(x + 9525, 104775, 361950, 171450, 'dsp:txXfrm')) + '</dsp:sp>'
export const drawing = (shapes: string) =>
  `${HEAD}<dsp:drawing xmlns:dsp="${DSP}" xmlns:dgm="${DGM}" xmlns:a="${A}" xmlns:r="${R}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${shapes}</dsp:spTree></dsp:drawing>`
/** `points`: the style label of the shape of each `text`, and which of how many it is */
export const data = (relId?: string, points: [text: string, label: string, i?: number, n?: number][] = []) =>
  `${HEAD}<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}"><dgm:ptLst>` +
  points.map(([t, l, i = 0, n = 1]) => `<dgm:pt modelId="{${t}}" type="pres"><dgm:prSet presStyleLbl="${l}" presStyleIdx="${i}" presStyleCnt="${n}"/></dgm:pt>`).join('') +
  '</dgm:ptLst>' +
  (relId ? `<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="${DSP}" relId="${relId}" minVer="${DGM}"/></a:ext></dgm:extLst>` : '') +
  '</dgm:dataModel>'
export const COLORS = 'application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml'
/** a colors part: for each style label, the colors of its text */
export const colors = (lists: Record<string, [meth: string, ...rgb: string[]]>) =>
  `${HEAD}<dgm:colorsDef xmlns:dgm="${DGM}" xmlns:a="${A}">` +
  Object.entries(lists)
    .map(([name, [meth, ...list]]) => `<dgm:styleLbl name="${name}"><dgm:fillClrLst/><dgm:txFillClrLst${meth ? ` meth="${meth}"` : ''}>${list.map((c) => `<a:srgbClr val="${c}"/>`).join('')}</dgm:txFillClrLst></dgm:styleLbl>`)
    .join('') +
  '</dgm:colorsDef>'
export const relIds = (dm: string, cs?: string) => `<dgm:relIds xmlns:dgm="${DGM}" r:dm="${dm}"${cs ? ` r:cs="${cs}"` : ''}/>`
/** a graphic frame at 1in, 1in of 1000000 × 400000 EMU */
export const dgmFrame = (id: number, dm: string, cs?: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="d${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(914400, 914400, 1000000, 400000, 'p:xfrm')}<a:graphic><a:graphicData uri="${DGM}">${relIds(dm, cs)}</a:graphicData></a:graphic></p:graphicFrame>`
export const PNG = 'png bytes'

export interface One {
  data?: string
  drawing?: string | null
  colors?: string
  rels?: [string, string, string][]
  /** the drawing relationship, instead of the usual one */
  rel?: [string, string, string, boolean?]
}
/** a deck whose first slide has shape 2 and a diagram frame (ids 3, 4…) for each of `diagrams` */
export function deck(diagrams: One[], extra: [number, string][] = []): Deck {
  const out: Deck = { els: [[2, sp(2)]], rels: [], parts: {}, types: {} }
  diagrams.forEach((d, i) => {
    const n = i + 1
    out.els.push([i + 3, dgmFrame(i + 3, `rDm${n}`, d.colors ? `rCs${n}` : undefined)])
    if (d.colors) {
      out.rels.push([`rCs${n}`, 'diagramColors', `../diagrams/colors${n}.xml`])
      out.parts[`ppt/diagrams/colors${n}.xml`] = d.colors
      out.types[`ppt/diagrams/colors${n}.xml`] = COLORS
    }
    out.rels.push(['rDm' + n, 'diagramData', `../diagrams/data${n}.xml`], d.rel ?? [`rDr${n}`, DRAWING, `../diagrams/drawing${n}.xml`])
    out.parts[`ppt/diagrams/data${n}.xml`] = d.data ?? data(`rDr${n}`)
    out.types[`ppt/diagrams/data${n}.xml`] = 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml'
    if (d.drawing !== null) {
      out.parts[`ppt/diagrams/drawing${n}.xml`] = d.rels ? [d.drawing ?? drawing(node(`n${n}`, 0)), d.rels] : (d.drawing ?? drawing(node(`n${n}`, 0)))
      out.types[`ppt/diagrams/drawing${n}.xml`] = 'application/vnd.ms-office.drawingml.diagramDrawing+xml'
    }
  })
  out.els.push(...extra)
  return out
}

export const inline = (dm: string, cx = 1000000, cy = 400000, cs?: string) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="d"/><a:graphic><a:graphicData uri="${DGM}">${relIds(dm, cs)}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
export const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${type.includes('/') ? type : `${R}/${type}`}" Target="${target}"/>`

export function docx(body: string, drawn: string | null = drawing(node('Wd', 0)), header: boolean | number = false, extra: { data?: string; colors?: string } = {}) {
  const rels = rel('rDm', 'diagramData', 'diagrams/data1.xml') + rel('rDr', DRAWING, 'diagrams/drawing1.xml') + (extra.colors ? rel('rCs', 'diagramColors', 'diagrams/colors1.xml') : '')
  const hdr: Record<string, string> = header
    ? {
        'word/header1.xml': `${HEAD}<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="${A}">${inline('rDm').repeat(Number(header))}</w:hdr>`,
        'word/_rels/header1.xml.rels': `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
      }
    : {}
  return bareDocx(body, {
    rels: (header ? rel('rH', 'header', 'header1.xml') : rels),
    ...(header ? { sectPr: '<w:headerReference w:type="default" r:id="rH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' } : {}),
    files: { 'word/diagrams/data1.xml': extra.data ?? data('rDr'), ...(extra.colors ? { 'word/diagrams/colors1.xml': extra.colors } : {}), ...(drawn === null ? {} : { 'word/diagrams/drawing1.xml': drawn }), ...hdr },
  })
}
