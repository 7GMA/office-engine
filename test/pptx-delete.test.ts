/**
 * Deleting from a slide: the save leaves out what belonged to the deleted elements (their animations, the ends of
 * connectors on them, their charts, documents and media), and nothing else; undo brings all of it back.
 */
import { describe, expect, test } from 'bun:test'
import { compact, downloadCopy, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { ShapeOp, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip, writeZip, type PartData } from '../src/core/zipwrite'
import { OpcPackage } from '../src/core/opc'
import { dropDeleted, type Deleted } from '../src/core/pptx/prune'
import { assertPackageClosed, unzipBlob } from './package-closed'
import { after, bld, buildDeck, click, effect, frame, fullDeck, mainSeq, mediaNode, onClickOf, para, relsXml, root, sp, type Deck } from './pptx-delete-deck'

const NOTE = 'office-engine/deleted.xml'
const TOPS = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]
const drop = (...tops: number[]): ShapeOp[] => tops.map((top) => ({ op: 'delete', top }))

async function open(deck: Deck | Blob) {
  const file = deck instanceof Blob ? deck : await buildDeck(deck)
  const engine = new Engine(() => {})
  await engine.open(file, {})
  const save = async () => {
    const blob = (await engine.call('save', [])) as Blob
    // (what a collaboration notes of deletions is never in a file a person saves)
    expect(Object.keys(await unzipBlob(blob))).not.toContain(NOTE)
    return blob
  }
  const texts = async (blob?: Blob) => Object.fromEntries(Object.entries(await unzipBlob(blob ?? (await save()))).map(([k, v]) => [k, new TextDecoder().decode(v)]))
  return { engine, file, save, texts, ops: (...ops: ShapeOp[]) => engine.call('pptx.shapes', [0, ops]) as Promise<SlideModel> }
}
const SLIDE = 'ppt/slides/slide1.xml'
/** the parts of the deck's own elements that are in a package */
const own = (parts: Record<string, string>) => Object.keys(parts).filter((p) => /media\/(?!image1)|charts\/(chart|style)1\d|book|diagrams|ink|doc1/.test(p)).filter((p) => !p.endsWith('.rels')).sort()

/** a slide of plain shapes 2, 3, 4… with `timing` */
const shapes = (n: number, timing: string): Deck => ({ els: Array.from({ length: n }, (_, i) => [i + 2, sp(i + 2)]), timing, rels: [], parts: {}, types: {} })
/** the effects of the main sequence, click by click: the shape, how it starts, and the delay of its group */
function sequence(xml: string) {
  const out: string[][] = []
  const main = xml.slice(xml.indexOf('nodeType="mainSeq"'), xml.indexOf('</p:seq>'))
  let delay = ''
  for (const m of main.matchAll(/<p:cond delay="(\w+)"\/>|nodeType="(\w+)Effect".*?spid="(\d+)"/g)) {
    if (m[1] === 'indefinite') out.push([])
    else if (m[1]) delay = m[1]
    else out.at(-1)!.push(`${m[3]} ${m[2]} ${delay}`)
  }
  return out
}

describe('pptx: what a deleted element leaves', () => {
  test('goes from the saved file: parts, relationships, content types, animations, connector ends', async () => {
    const d = await open(fullDeck())
    await d.ops(...drop(...TOPS))
    const saved = await d.save()
    await assertPackageClosed(saved, d.file)
    const parts = await d.texts(saved)
    // (the picture the second slide shows too stays)
    expect(own(parts)).toEqual(['ppt/media/shared.png'])
    expect(parts[SLIDE]).not.toContain('p:timing')
    expect([...parts['ppt/slides/_rels/slide1.xml.rels'].matchAll(/Id="(\w+)"/g)].map((m) => m[1])).toEqual(['rIdLayout'])
    expect(parts['[Content_Types].xml']).not.toMatch(/chart1[123]\.xml|diagrams|ink1/)
  })

  test('one element at a time: what another still uses stays', async () => {
    const d = await open(fullDeck())
    const all = own(await d.texts(d.file))
    const without = async (...tops: number[]) => {
      const one = await open(d.file)
      await one.ops(...drop(...tops))
      const saved = await one.save()
      await assertPackageClosed(saved, d.file)
      const left = own(await one.texts(saved))
      return all.filter((p) => !left.includes(p)).map((p) => p.replace(/^ppt\//, ''))
    }
    expect(await without(3)).toEqual([])
    expect(await without(14)).toEqual([])
    expect(await without(14, 15)).toEqual(['media/twice.png'])
    expect(await without(5)).toEqual(['charts/chart11.xml', 'charts/style11.xml', 'embeddings/book11.xlsx'])
    expect(await without(7)).toEqual(['diagrams/colors1.xml', 'diagrams/data1.xml', 'diagrams/drawing1.xml', 'diagrams/layout1.xml', 'diagrams/quickStyle1.xml'])
    expect(await without(8)).toEqual(['embeddings/doc1.docx', 'media/olepic.png'])
    // the poster of the video is the icon of the sound too
    expect(await without(9)).toEqual(['media/movie.mp4'])
    expect(await without(9, 10)).toEqual(['media/movie.mp4', 'media/poster.png', 'media/sound.mp3'])
    expect(await without(11)).toEqual(['charts/chart13.xml', 'charts/style13.xml', 'embeddings/book13.xlsx', 'ink/ink1.xml', 'media/ingroup.png', 'media/inkpic.png'])
  })

  test('undo brings the file back as it was, redo leaves it out again', async () => {
    const d = await open(fullDeck())
    const before = await d.texts(d.file)
    await d.ops(...drop(11))
    await d.ops(...drop(2, 8, 9))
    const deleted = await d.texts()
    for (let i = 0; i < 2; i++) await d.engine.call('pptx.undo', [])
    expect(await d.texts()).toEqual(before)
    for (let i = 0; i < 2; i++) await d.engine.call('pptx.undo', [true])
    expect(await d.texts()).toEqual(deleted)
  })

  test('a relationship the file came with and nothing uses is left alone', async () => {
    const deck = fullDeck()
    deck.rels.push(['rIdStray', 'image', '../media/stray.png'])
    deck.parts['ppt/media/stray.png'] = 'stray'
    const d = await open(deck)
    await d.ops(...drop(4))
    const parts = await d.texts()
    expect(parts['ppt/media/stray.png']).toBe('stray')
    expect(parts['ppt/slides/_rels/slide1.xml.rels']).toContain('rIdStray')
    expect(parts['ppt/media/own.png']).toBeUndefined()
  })

  test('a copy of the slide takes nothing of what was deleted, and the original can have it back', async () => {
    const d = await open(fullDeck())
    await d.ops(...drop(5))
    await d.engine.call('pptx.slides', [{ op: 'duplicate', index: 0 }])
    const parts = await d.texts()
    // (the group's chart and its workbook are copied for the second slide; the workbook of the deleted chart is
    // neither kept for the original nor copied)
    expect(Object.keys(parts).filter((p) => /^ppt\/embeddings\/book/.test(p))).toEqual(['ppt/embeddings/book13.xlsx', 'ppt/embeddings/book2.xlsx'])
    await d.engine.call('pptx.undo', [])
    await d.engine.call('pptx.undo', [])
    expect(await d.texts()).toEqual(await d.texts(d.file))
  })

  test('a new shape does not take the id, and with it the animation, of a deleted one', async () => {
    const d = await open(shapes(2, root(mainSeq(click(after(0, effect(3, 'clickEffect')))))))
    await d.ops(...drop(3))
    const m = await d.ops({ op: 'insert', kind: 'rect', box: { x: 0, y: 0, w: 10, h: 10 } })
    expect(m.els.map((e) => e.top)).toEqual([2, 4])
    expect((await d.texts())[SLIDE]).not.toContain('p:timing')
  })
})

describe('pptx: the animations left when a shape is deleted', () => {
  const timing = () =>
    root(mainSeq(
      click(after(0, effect(2, 'clickEffect', para(0))), after(500, effect(3, 'afterEffect'), effect(4, 'withEffect')), after(1500, effect(5, 'afterEffect'))),
      click(after(0, effect(3, 'clickEffect'))),
      click(after(0, effect(5, 'clickEffect'), effect(2, 'withEffect'))),
    )) + bld([2, 'p'], [3])

  test('keep their order: a group takes the place and the time of one that went', async () => {
    const d = await open(shapes(4, timing()))
    await d.ops(...drop(2))
    const xml = (await d.texts())[SLIDE]
    expect(sequence(xml)).toEqual([['3 click 0', '4 with 0', '5 after 1000'], ['3 click 0'], ['5 click 0']])
    expect(xml).not.toContain('spid="2"')
    expect(xml).toContain('<p:bldP spid="3" grpId="0"/>')
  })

  test('a click step with nothing left goes, and the first effect left of a group starts as the one before it did', async () => {
    const d = await open(shapes(4, timing()))
    await d.ops(...drop(3))
    expect(sequence((await d.texts())[SLIDE])).toEqual([['2 click 0', '4 after 500', '5 after 1500'], ['5 click 0', '2 with 0']])
  })

  test('a sequence a click on the deleted shape starts goes with it, and the build entries of its effects', async () => {
    const d = await open(shapes(3, root(onClickOf(2, click(after(0, effect(3, 'clickEffect', '', 0)))), mediaNode(4, 'video')) + bld([3])))
    await d.ops(...drop(2))
    const xml = (await d.texts())[SLIDE]
    expect(xml).not.toContain('interactiveSeq')
    expect(xml).not.toContain('bldLst')
    expect(xml).toContain('<p:spTgt spid="4">')
  })
})

/** two objects as PowerPoint 2007 wrote them: each names its shape of the slide's legacy drawing, which shows its picture */
function legacyDeck(vmlIds: [string, string] = ['id="_x0000_s1026"', 'id="Object 2" o:spid="_x0000_s1027"']): Deck {
  const object = (id: number, spid: string, rid: string) => frame(id, 'http://schemas.openxmlformats.org/presentationml/2006/ole', `<p:oleObj spid="${spid}" r:id="${rid}" progId="Word.Document.12"><p:embed/></p:oleObj>`)
  const shape = (ids: string, rid: string) => `<v:shape ${ids} type="#_x0000_t75" style="width:10pt"><v:imagedata o:relid="${rid}" o:title="preview ${rid}"/></v:shape>`
  return {
    els: [
      [2, object(2, '_x0000_s1026', 'rIdA')],
      [3, object(3, '_x0000_s1027', 'rIdB')],
    ],
    rels: [
      ['rIdA', 'package', '../embeddings/a.docx'],
      ['rIdB', 'package', '../embeddings/b.docx'],
      ['rIdVml', 'vmlDrawing', '../drawings/vmlDrawing1.vml'],
    ],
    parts: {
      'ppt/embeddings/a.docx': 'document a',
      'ppt/embeddings/b.docx': 'document b',
      'ppt/drawings/vmlDrawing1.vml': [
        `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><o:shapelayout v:ext="edit"/>${shape(vmlIds[0], 'rId1')}${shape(vmlIds[1], 'rId2')}</xml>`,
        [['rId1', 'image', '../media/a.png'], ['rId2', 'image', '../media/b.png']],
      ],
      'ppt/media/a.png': 'preview of a',
      'ppt/media/b.png': 'preview of b',
    },
    types: {},
  }
}
const VML = 'ppt/drawings/vmlDrawing1.vml'

describe('pptx: the preview of a deleted object in the legacy drawing', () => {
  test('goes with the object: its shape, its relationship and its picture; the other stays', async () => {
    for (const [top, gone, kept] of [[2, 'a', 'b'], [3, 'b', 'a']] as const) {
      const d = await open(legacyDeck())
      await d.ops(...drop(top))
      const saved = await d.save()
      await assertPackageClosed(saved, d.file)
      const parts = await d.texts(saved)
      expect(parts[`ppt/media/${gone}.png`]).toBeUndefined()
      expect(parts[`ppt/embeddings/${gone}.docx`]).toBeUndefined()
      expect(parts[`ppt/media/${kept}.png`]).toBe(`preview of ${kept}`)
      expect(parts[VML]).not.toContain(`preview rId${gone === 'a' ? 1 : 2}`)
      expect(parts[VML]).toContain(`preview rId${gone === 'a' ? 2 : 1}`)
      await d.engine.call('pptx.undo', [])
      expect(await d.texts()).toEqual(await d.texts(d.file))
    }
  })

  test('stays where the drawing does not say for certain which shape is the object\'s', async () => {
    // two shapes of one id
    const d = await open(legacyDeck(['id="_x0000_s1026"', 'id="_x0000_s1026"']))
    await d.ops(...drop(2))
    const parts = await d.texts()
    expect(parts['ppt/media/a.png']).toBe('preview of a')
    expect(parts[VML]).toContain('preview rId1')
    expect(parts['ppt/embeddings/a.docx']).toBeUndefined()
  })

  test('stays while another object shows the same shape, and the drawing goes with the last object', async () => {
    const d = await open(legacyDeck())
    await d.engine.call('pptx.shapes', [0, [{ op: 'duplicate', top: 2 }]])
    await d.ops(...drop(2))
    expect((await d.texts())['ppt/media/a.png']).toBe('preview of a')
    const m = (await d.engine.call('pptx.slide', [0])) as SlideModel
    await d.ops(...drop(...m.els.map((e) => e.top!)))
    expect(Object.keys(await d.texts()).filter((p) => /vml|media\/[ab]/.test(p))).toEqual([])
  })
})

describe('pptx: the thumbnail of the package', () => {
  const THUMB = 'docProps/thumbnail.jpeg'

  test('goes when a save leaves something of a deleted element out, and is back with undo', async () => {
    const d = await open(fullDeck())
    expect((await d.texts(d.file))[THUMB]).toBeDefined()
    await d.ops(...drop(5))
    const saved = await d.save()
    await assertPackageClosed(saved, d.file)
    const parts = await d.texts(saved)
    expect(parts[THUMB]).toBeUndefined()
    expect(parts['_rels/.rels']).not.toContain('thumbnail')
    expect(parts['[Content_Types].xml']).not.toMatch(/thumbnail|Extension="jpeg"/)
    await d.engine.call('pptx.undo', [])
    expect(await d.texts()).toEqual(await d.texts(d.file))
  })

  /** the package has no thumbnail, no relationship to one and no content type for one */
  const without = async (d: Awaited<ReturnType<typeof open>>) => {
    const saved = await d.save()
    await assertPackageClosed(saved, d.file)
    const parts = await d.texts(saved)
    expect(parts[THUMB]).toBeUndefined()
    expect(parts['_rels/.rels']).not.toContain('thumbnail')
    expect(parts['[Content_Types].xml']).not.toMatch(/thumbnail|Extension="jpeg"/)
  }

  test('goes after a deletion that leaves nothing else to drop: a text box, a picture another still shows', async () => {
    for (const [deck, top] of [[shapes(2, ''), 2], [fullDeck(), 14]] as const) {
      const d = await open(deck)
      await d.ops(...drop(top))
      await without(d)
      await d.engine.call('pptx.undo', [])
      expect((await d.texts())[THUMB]).toBeDefined()
    }
  })

  test('goes after a slide was deleted, is there again after undo, goes after redo', async () => {
    const d = await open(shapes(2, ''))
    await d.engine.call('pptx.slides', [{ op: 'delete', index: 1 }])
    await without(d)
    await d.engine.call('pptx.undo', [])
    expect((await d.texts())[THUMB]).toBeDefined()
    await d.engine.call('pptx.undo', [true])
    await without(d)
  })

  test('stays in a file that was not edited, and after edits that delete nothing', async () => {
    const d = await open(shapes(2, ''))
    expect((await d.texts())[THUMB]).toBeDefined()
    await d.ops({ op: 'xfrm', top: 2, box: { x: 5, y: 5, w: 50, h: 50 } })
    await d.engine.call('pptx.slides', [{ op: 'duplicate', index: 0 }])
    expect((await d.texts())[THUMB]).toBeDefined()
    // (an added slide taken back is not a slide deleted)
    await d.engine.call('pptx.undo', [])
    expect((await d.texts())[THUMB]).toBeDefined()
  })
})

describe('pptx: a snapshot made a copy to keep', () => {
  const openCopy = (blob: Blob) => DocumentClient.open(blob, { worker: false })
  const bytesOf = async (blob: Blob) => new Uint8Array(await blob.arrayBuffer())
  /** a deck with chart 5 deleted, as `compact` saves it: the chart and the note are in it */
  async function snapshotFile() {
    const d = await open(fullDeck())
    await d.ops(...drop(5))
    await d.engine.call('collab.pptx.keep', [true])
    return bytesOf((await d.engine.call('save', [])) as Blob)
  }

  test('is the file itself only when it is a package seen to hold no note', async () => {
    const plain = await bytesOf(await buildDeck(fullDeck()))
    expect(await downloadCopy(plain, openCopy)).toBe(plain)
    const clean = await downloadCopy(await snapshotFile(), openCopy)
    expect(Object.keys(await unzipBlob(new Blob([clean as BlobPart])))).not.toContain(NOTE)
  })

  test('is an error, not the file, when the snapshot cannot be read', async () => {
    const file = await snapshotFile()
    const dv = new DataView(file.buffer)
    const end = file.length - 22
    // cut off, and a directory that lists fewer parts than it says (the last one is the note)
    await expect(downloadCopy(file.slice(0, file.length - 40), openCopy)).rejects.toThrow()
    const short = file.slice()
    let at = dv.getUint32(end + 16, true)
    for (let i = 0; i < dv.getUint16(end + 10, true) - 1; i++) at += 46 + dv.getUint16(at + 28, true) + dv.getUint16(at + 30, true) + dv.getUint16(at + 32, true)
    short[at] = 0
    await expect(downloadCopy(short, openCopy)).rejects.toThrow('damaged')
    await expect(downloadCopy(new TextEncoder().encode('not a package at all, but long enough'), openCopy)).rejects.toThrow()
  })

  test('is an error when the note cannot be read, though the deck opens', async () => {
    for (const note of ['<deleted>not json</deleted>', '<deleted>{}</deleted>', '<deleted>[["ppt/slides/slide1.xml",[1]]]</deleted>', '<deleted>[', '']) {
      const zip = await ZipArchive.open(new BlobSource(new Blob([(await snapshotFile()) as BlobPart])))
      const damaged = await bytesOf(await rebuildZip(zip, new Map([[NOTE, note]])))
      await expect(downloadCopy(damaged, openCopy)).rejects.toThrow()
      const d = await open(new Blob([damaged as BlobPart]))
      expect(((await d.engine.call('pptx.slide', [0])) as SlideModel).els.length).toBeGreaterThan(0)
    }
  })
})

describe('pptx: the cost of a save after deletions', () => {
  /** a bare package of `n` slides, each with a legacy drawing of two objects, one of them noted as deleted */
  async function slidesWithObjects(n: number) {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const parts = new Map<string, PartData>([
      ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
      ['_rels/.rels', relsXml(Array.from({ length: n }, (_, i) => [`r${i}`, 'slide', `ppt/slides/s${i}.xml`]))],
    ])
    const deleted: Deleted = new Map()
    for (let i = 0; i < n; i++) {
      parts.set(`ppt/slides/s${i}.xml`, `<p:sld xmlns:p="p" xmlns:r="${R}"><p:cSld><p:spTree><p:oleObj spid="_x0000_s2" r:id="b"/></p:spTree></p:cSld></p:sld>`)
      parts.set(`ppt/slides/_rels/s${i}.xml.rels`, relsXml([['b', 'package', `../e/b${i}.bin`], ['v', 'vmlDrawing', `../d/v${i}.vml`]]))
      parts.set(`ppt/e/b${i}.bin`, 'x')
      parts.set(`ppt/d/v${i}.vml`, '<xml xmlns:v="v"><v:shape id="_x0000_s1"/><v:shape id="_x0000_s2"/></xml>')
      deleted.set(`ppt/slides/s${i}.xml`, new Set(['#2', 'vml _x0000_s1']))
    }
    return { zip: await ZipArchive.open(new BlobSource(await writeZip(parts))), deleted }
  }

  test('grows with the number of slides that had an old-style object deleted, not with its square', async () => {
    /** the fastest of three prunings of `n` such slides, as a save does it */
    const cost = async (n: number) => {
      const { zip, deleted } = await slidesWithObjects(n)
      let best = Infinity
      for (let i = 0; i < 3; i++) {
        const pkg = new OpcPackage(zip)
        const t = performance.now()
        await dropDeleted(pkg, [...deleted.keys()], deleted)
        best = Math.min(best, performance.now() - t)
        expect(await pkg.text('ppt/d/v0.vml')).not.toContain('_x0000_s1')
      }
      return best
    }
    await cost(50)
    // (four times the slides: about four times the time; a walk of the package for each slide gave about sixteen)
    const small = await cost(100)
    expect((await cost(400)) / small).toBeLessThan(9)
  }, 60_000)
})

// ---------------------------------------------------------------- collaboration

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
type Copy = { client: DocumentClient; collab: Collab }

async function join(hub: CollabHub, src: Blob, name: string, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
  return { client, collab }
}
async function settle(cs: Copy[]) {
  for (let i = 0; i < 400; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
/** the copies have one fingerprint and save the same parts; returns those */
async function same(cs: Copy[]) {
  expect(new Set(await Promise.all(cs.map((c) => c.client.direct('collab.digest')))).size).toBe(1)
  const files = await Promise.all(cs.map(async (c) => unzipBlob((await c.client.call('save')) as Blob)))
  expect(Object.keys(files[0])).not.toContain(NOTE)
  for (const f of files.slice(1)) expect(f).toEqual(files[0])
  return Object.keys(files[0])
}

describe('pptx: deleting in a room', () => {
  test('a slide deleted before the snapshot: the joiner and the download drop the thumbnail as the others do', async () => {
    const upload = await buildDeck(fullDeck())
    const hub = new CollabHub()
    const a = await join(hub, upload, 'Ann')
    await a.client.call('pptx.slides', { op: 'delete', index: 1 })
    await settle([a])
    const server = await DocumentClient.open(upload, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const file = (await server.call('save')) as Blob
    expect(Object.keys(await unzipBlob(file))).toContain('docProps/thumbnail.jpeg')
    const clean = await downloadCopy(new Uint8Array(await file.arrayBuffer()), (b) => DocumentClient.open(b, { worker: false }))
    expect(Object.keys(await unzipBlob(clean))).not.toContain('docProps/thumbnail.jpeg')
    hub.snapshot('r', snap)
    const j = await join(hub, file, 'Joe', snap.seq)
    const parts = await same([a, j])
    expect(parts).not.toContain('docProps/thumbnail.jpeg')
    for (const c of [a, j]) c.collab.close()
  })

  test('a copy that joins from a snapshot saves what the others do, before and after the deletion is taken back', async () => {
    const upload = await buildDeck(fullDeck())
    const hub = new CollabHub()
    const a = await join(hub, upload, 'Ann')
    const b = await join(hub, upload, 'Bob')
    await a.client.call('pptx.shapes', 0, drop(5, 9))
    await settle([a, b])
    const server = await DocumentClient.open(upload, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const file = (await server.call('save')) as Blob
    hub.snapshot('r', snap)
    const j = await join(hub, file, 'Joe', snap.seq)
    expect(await same([a, b, j])).not.toContain('ppt/media/movie.mp4')
    await a.client.call('pptx.undo')
    await settle([a, b, j])
    expect(await same([a, b, j])).toContain('ppt/media/movie.mp4')
    expect(await j.client.call('pptx.slide', 0)).toEqual(await a.client.call('pptx.slide', 0))
    await a.client.call('pptx.undo', true)
    await settle([a, b, j])
    await j.client.call('pptx.slides', { op: 'duplicate', index: 0 })
    await settle([a, b, j])
    expect(await same([a, b, j])).not.toContain('ppt/media/movie.mp4')
    for (const c of [a, b, j]) c.collab.close()
  })
})
