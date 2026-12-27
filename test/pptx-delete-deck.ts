/**
 * A deck for tests of deleting from a slide: the sample presentation with a first slide that has every kind of element
 * with a part of its own, a group, a connector, and animations on them.
 */
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { writeZip, type PartData } from '../src/core/zipwrite'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

export interface Deck {
  /** the elements of the slide's shape tree, each with its top id */
  els: [id: number, xml: string][]
  /** the children of `p:timing` */
  timing?: string
  rels: [id: string, type: string, target: string, external?: boolean][]
  parts: Record<string, string | [xml: string, rels: [string, string, string][]]>
  types: Record<string, string>
}

const rel = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${id}" Type="${type.includes('/') ? type : `${R}/${type}`}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`
export const relsXml = (list: [string, string, string, boolean?][]) => `${HEAD}<Relationships xmlns="${PKG}">${list.map((r) => rel(...r)).join('')}</Relationships>`

const xfrm = (id: number, p = 'a') => `<${p}:xfrm><a:off x="${id * 100000}" y="${id * 90000}"/><a:ext cx="900000" cy="600000"/></${p}:xfrm>`
export const sp = (id: number, text = `shape ${id}`, hlink = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(id)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US">${hlink}</a:rPr><a:t>${text}</a:t></a:r></a:p><a:p><a:r><a:t>second</a:t></a:r></a:p></p:txBody></p:sp>`
export const pic = (id: number, embed: string, nv = '') =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="p${id}"/><p:cNvPicPr/><p:nvPr>${nv}</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="${embed}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(id)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
const media = (link: string, embed: string, kind: 'video' | 'audio') =>
  `<a:${kind}File r:link="${link}"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="${embed}"/></p:ext></p:extLst>`
export const frame = (id: number, uri: string, data: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="f${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(id, 'p')}<a:graphic><a:graphicData uri="${uri}">${data}</a:graphicData></a:graphic></p:graphicFrame>`
export const chart = (id: number, rid: string) =>
  frame(id, 'http://schemas.openxmlformats.org/drawingml/2006/chart', `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/>`)
export const group = (id: number, kids: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="g${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${kids}</p:grpSp>`
export const cxn = (id: number, from: number, to: number) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="c${id}"/><p:cNvCxnSpPr><a:stCxn id="${from}" idx="0"/><a:endCxn id="${to}" idx="2"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(id)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`

// ---- animations

let tn = 10
const tgt = (spid: number, sub = '') => `<p:tgtEl><p:spTgt spid="${spid}">${sub}</p:spTgt></p:tgtEl>`
export const para = (n: number) => `<p:txEl><p:pRg st="${n}" end="${n}"/></p:txEl>`
export const effect = (spid: number, start: 'clickEffect' | 'withEffect' | 'afterEffect', sub = '', grp = 0) =>
  `<p:par><p:cTn id="${tn++}" presetID="10" presetClass="entr" grpId="${grp}" nodeType="${start}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
  `<p:set><p:cBhvr><p:cTn id="${tn++}" dur="1"/>${tgt(spid, sub)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>` +
  `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${tn++}" dur="500"/>${tgt(spid, sub)}</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>`
/** a group of effects that start together, `delay` after the click */
export const after = (delay: number, ...effects: string[]) =>
  `<p:par><p:cTn id="${tn++}" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${effects.join('')}</p:childTnLst></p:cTn></p:par>`
export const click = (...groups: string[]) =>
  `<p:par><p:cTn id="${tn++}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>${groups.join('')}</p:childTnLst></p:cTn></p:par>`
export const mainSeq = (...clicks: string[]) =>
  `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${clicks.join('')}</p:childTnLst></p:cTn>` +
  `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`
export const onClickOf = (trigger: number, ...clicks: string[]) =>
  `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${tn++}" restart="whenNotActive" fill="hold" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0">${tgt(trigger)}</p:cond></p:stCondLst><p:childTnLst>${clicks.join('')}</p:childTnLst></p:cTn>` +
  `<p:nextCondLst><p:cond evt="onClick" delay="0">${tgt(trigger)}</p:cond></p:nextCondLst></p:seq>`
export const mediaNode = (spid: number, kind: 'video' | 'audio') =>
  `<p:${kind}><p:cMediaNode vol="80000"><p:cTn id="${tn++}" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>${tgt(spid)}</p:cMediaNode></p:${kind}>`
export const root = (...kids: string[]) => `<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${kids.join('')}</p:childTnLst></p:cTn></p:par></p:tnLst>`
export const bld = (...entries: [spid: number, build?: string][]) => `<p:bldLst>${entries.map(([s, b]) => `<p:bldP spid="${s}" grpId="0"${b ? ` build="${b}"` : ''}/>`).join('')}</p:bldLst>`

export const slideXml = (els: string, timing = '') =>
  `${HEAD}<p:sld xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${els}</p:spTree></p:cSld>` +
  `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${timing ? `<p:timing>${timing}</p:timing>` : ''}</p:sld>`

// ---- the full deck

const CT = 'application/vnd.openxmlformats-officedocument.'
const DGM = CT + 'drawingml.diagram'
const chartParts = (n: number, book: boolean): Deck['parts'] => ({
  [`ppt/charts/chart${n}.xml`]: [
    `${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}"><c:chart><c:plotArea/></c:chart>${book ? '<c:externalData r:id="rId1"/>' : ''}</c:chartSpace>`,
    book ? [['rId1', 'package', `../embeddings/book${n}.xlsx`], ['rId2', 'http://schemas.microsoft.com/office/2011/relationships/chartStyle', `style${n}.xml`]] : [],
  ],
  ...(book ? { [`ppt/embeddings/book${n}.xlsx`]: `workbook ${n} secret`, [`ppt/charts/style${n}.xml`]: '<cs/>' } : {}),
})

/**
 * Elements (top ids): 2 text shape with a link, 3 picture (its image on slide 2 as well), 4 picture of its own, 5 chart
 * with a workbook, 6 chart without, 7 SmartArt, 8 embedded document, 9 video, 10 audio, 11 group (20 picture, 21 chart, 22
 * shape, 23 ink), 12 connector (2 → 4), 13 plain shape, 14 and 15 one picture shown twice.
 */
export function fullDeck(): Deck {
  tn = 10
  const oleData =
    `<mc:AlternateContent><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v"><p:oleObj name="Document" r:id="rIdOle" imgW="1" imgH="1" progId="Word.Document.12"><p:embed/></p:oleObj></mc:Choice>` +
    `<mc:Fallback><p:oleObj name="Document" r:id="rIdOle" progId="Word.Document.12"><p:embed/>${pic(0, 'rIdOlePic')}</p:oleObj></mc:Fallback></mc:AlternateContent>`
  const ink = `<mc:AlternateContent><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:contentPart r:id="rIdInk"><p14:nvContentPartPr><p14:cNvPr id="23" name="ink"/><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr></p:contentPart></mc:Choice><mc:Fallback>${pic(23, 'rIdInkPic')}</mc:Fallback></mc:AlternateContent>`
  return {
    els: [
      [2, sp(2, 'linked', '<a:hlinkClick r:id="rIdLink"/>')],
      [3, pic(3, 'rIdShared')],
      [4, pic(4, 'rIdOwn')],
      [5, chart(5, 'rIdChart1')],
      [6, chart(6, 'rIdChart2')],
      [7, frame(7, 'http://schemas.openxmlformats.org/drawingml/2006/diagram', '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rIdDm" r:lo="rIdLo" r:qs="rIdQs" r:cs="rIdCs"/>')],
      [8, frame(8, 'http://schemas.openxmlformats.org/presentationml/2006/ole', oleData)],
      [9, pic(9, 'rIdPoster', media('rIdVideoLink', 'rIdVideo', 'video'))],
      [10, pic(10, 'rIdIcon', media('rIdAudioLink', 'rIdAudio', 'audio'))],
      [11, group(11, pic(20, 'rIdInGroup') + chart(21, 'rIdChart3') + sp(22) + ink)],
      [12, cxn(12, 2, 4)],
      [13, sp(13)],
      [14, pic(14, 'rIdTwice')],
      [15, pic(15, 'rIdTwice')],
    ],
    timing:
      root(
        mainSeq(
          click(after(0, effect(2, 'clickEffect', para(0))), after(500, effect(3, 'afterEffect')), after(1000, effect(5, 'afterEffect'), effect(6, 'withEffect'))),
          click(after(0, effect(4, 'clickEffect'), effect(7, 'withEffect'), effect(11, 'withEffect'))),
          click(after(0, effect(5, 'clickEffect'), effect(13, 'withEffect')), after(500, effect(8, 'afterEffect'))),
          click(after(0, effect(20, 'clickEffect'), effect(22, 'withEffect', para(1)))),
        ),
        onClickOf(13, click(after(0, effect(14, 'clickEffect')))),
        mediaNode(9, 'video'),
        mediaNode(10, 'audio'),
      ) + bld([2, 'p'], [13], [22, 'p']),
    rels: [
      ['rIdLink', 'hyperlink', 'https://example.com/', true],
      ['rIdShared', 'image', '../media/shared.png'],
      ['rIdOwn', 'image', '../media/own.png'],
      ['rIdChart1', 'chart', '../charts/chart11.xml'],
      ['rIdChart2', 'chart', '../charts/chart12.xml'],
      ['rIdChart3', 'chart', '../charts/chart13.xml'],
      ['rIdDm', 'diagramData', '../diagrams/data1.xml'],
      ['rIdLo', 'diagramLayout', '../diagrams/layout1.xml'],
      ['rIdQs', 'diagramQuickStyle', '../diagrams/quickStyle1.xml'],
      ['rIdCs', 'diagramColors', '../diagrams/colors1.xml'],
      ['rIdDr', 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing', '../diagrams/drawing1.xml'],
      ['rIdOle', 'package', '../embeddings/doc1.docx'],
      ['rIdOlePic', 'image', '../media/olepic.png'],
      ['rIdPoster', 'image', '../media/poster.png'],
      ['rIdVideoLink', 'video', '../media/movie.mp4'],
      ['rIdVideo', 'http://schemas.microsoft.com/office/2007/relationships/media', '../media/movie.mp4'],
      ['rIdIcon', 'image', '../media/poster.png'],
      ['rIdAudioLink', 'audio', '../media/sound.mp3'],
      ['rIdAudio', 'http://schemas.microsoft.com/office/2007/relationships/media', '../media/sound.mp3'],
      ['rIdInGroup', 'image', '../media/ingroup.png'],
      ['rIdInk', 'customXml', '../ink/ink1.xml'],
      ['rIdInkPic', 'image', '../media/inkpic.png'],
      ['rIdTwice', 'image', '../media/twice.png'],
    ],
    parts: {
      ...Object.fromEntries(['shared', 'own', 'olepic', 'poster', 'ingroup', 'inkpic', 'twice'].map((n) => [`ppt/media/${n}.png`, `png ${n}`])),
      'ppt/media/movie.mp4': 'the video',
      'ppt/media/sound.mp3': 'the sound',
      'ppt/ink/ink1.xml': '<ink/>',
      'ppt/embeddings/doc1.docx': 'the document',
      ...chartParts(11, true),
      ...chartParts(12, false),
      ...chartParts(13, true),
      'ppt/diagrams/data1.xml': `${HEAD}<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:extLst><a:ext xmlns:a="${A}" uri="x"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rIdDr"/></a:ext></dgm:extLst></dgm:dataModel>`,
      'ppt/diagrams/layout1.xml': '<layout/>',
      'ppt/diagrams/quickStyle1.xml': '<style/>',
      'ppt/diagrams/colors1.xml': '<colors/>',
      'ppt/diagrams/drawing1.xml': '<drawing/>',
    },
    types: {
      ...Object.fromEntries([11, 12, 13].map((n) => [`ppt/charts/chart${n}.xml`, CT + 'drawingml.chart+xml'])),
      'ppt/diagrams/data1.xml': DGM + 'Data+xml',
      'ppt/diagrams/drawing1.xml': 'application/vnd.ms-office.drawingml.diagramDrawing+xml',
      'ppt/ink/ink1.xml': 'application/inkml+xml',
    },
  }
}

/** the sample presentation with its first slide replaced by `deck`; the second shows `ppt/media/shared.png` too, when the deck has it */
export async function buildDeck(deck: Deck): Promise<Blob> {
  const base = await ZipArchive.open(new BlobSource(Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob))
  const out = new Map<string, PartData>()
  for (const e of base.list()) if (!e.name.endsWith('/')) out.set(e.name, await base.bytes(e.name))
  const text = async (p: string) => new TextDecoder().decode(await base.bytes(p))
  const layout = /Id="([^"]+)"[^>]*slideLayout"[^>]*Target="([^"]+)"|Target="([^"]*slideLayout[^"]*)"/.exec(await text('ppt/slides/_rels/slide1.xml.rels'))!
  out.set('ppt/slides/slide1.xml', slideXml(deck.els.map((e) => e[1]).join(''), deck.timing))
  out.set('ppt/slides/_rels/slide1.xml.rels', relsXml([['rIdLayout', 'slideLayout', layout[2] ?? layout[3]], ...deck.rels]))
  if (deck.parts['ppt/media/shared.png']) out.set('ppt/slides/_rels/slide2.xml.rels', (await text('ppt/slides/_rels/slide2.xml.rels')).replace('</Relationships>', `${rel('rIdS', 'image', '../media/shared.png')}</Relationships>`))
  for (const [path, v] of Object.entries(deck.parts)) {
    const [xml, rels] = typeof v === 'string' ? [v, []] : v
    out.set(path, xml)
    if (rels.length) out.set(path.replace(/([^/]+)$/, '_rels/$1.rels'), relsXml(rels))
  }
  const defaults = [['png', 'image/png'], ['mp4', 'video/mp4'], ['mp3', 'audio/mpeg'], ['docx', CT + 'wordprocessingml.document'], ['xlsx', CT + 'spreadsheetml.sheet'], ['vml', CT + 'vmlDrawing']]
  let ct = await text('[Content_Types].xml')
  ct = ct.replace(
    '</Types>',
    defaults.filter(([e]) => !ct.includes(`Extension="${e}"`)).map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('') +
      Object.entries(deck.types).map(([p, t]) => `<Override PartName="/${p}" ContentType="${t}"/>`).join('') + '</Types>',
  )
  out.set('[Content_Types].xml', ct)
  return writeZip(out)
}
