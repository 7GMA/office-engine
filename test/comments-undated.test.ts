import { describe, expect, test } from 'bun:test'
import type { DocComment } from '../src/core/comments'
import { Engine } from '../src/core/worker/engine'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { rowsToXlsx } from '../src/core/convert'
import { blankPptx } from '../src/core/convert'

async function openXlsx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(src, {})
  const load = async (sheet: number) => {
    await engine.call('xlsx.load', [sheet])
    while (!events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === sheet && e.data.done)) await new Promise((r) => setTimeout(r, 5))
  }
  await load(0)
  const list = (await engine.call('comments.list', [])) as DocComment[]
  return { engine, info: info as any, list, events, load }
}

/** a workbook with a note on B2 (legacy comment only, as Excel writes notes) */
async function withNote(): Promise<Blob> {
  const base = await rowsToXlsx([['a', 'b'], ['c', 'd'], ['e', 'f']], 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const files = new Map<string, string | Uint8Array>()
  const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels'
  files.set(sheetRels, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>`)
  files.set('xl/comments1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Zed</author></authors><commentList><comment ref="B2" authorId="0" shapeId="0"><text><r><rPr><b/></rPr><t>Zed:</t></r><r><t xml:space="preserve">\nCheck me</t></r></text></comment></commentList></comments>`)
  files.set('xl/drawings/vmlDrawing1.vml', `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1025" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>`)
  const sheet = (await zip.text('xl/worksheets/sheet1.xml')).replace('</worksheet>', '<legacyDrawing r:id="rId2"/></worksheet>').replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
  files.set('xl/worksheets/sheet1.xml', sheet)
  const ct = (await zip.text('[Content_Types].xml')).replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>')
  files.set('[Content_Types].xml', ct)
  return rebuildZip(zip, files as Map<string, string>, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
}

async function openPptx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = (await engine.open(src, {})) as any
  const list = (await engine.call('comments.list', [])) as DocComment[]
  return { engine, info, list }
}

const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

/** a deck with two classic comments on its slide, the second without a date; `saved`: what the file says of itself */
async function classicDeck(saved?: string, dated = '2026-01-02T03:04:05.000'): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(await blankPptx()))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  const files = new Map<string, string>([
    [rels, (await zip.text(rels)).replace('</Relationships>', `<Relationship Id="rId9" Type="${REL}/comments" Target="../comments/comment1.xml"/></Relationships>`)],
    ['ppt/_rels/presentation.xml.rels', (await zip.text('ppt/_rels/presentation.xml.rels')).replace('</Relationships>', `<Relationship Id="rId99" Type="${REL}/commentAuthors" Target="commentAuthors.xml"/></Relationships>`)],
    ['ppt/commentAuthors.xml', `<p:cmAuthorLst xmlns:p="${P}"><p:cmAuthor id="1" name="Zed" initials="Z" lastIdx="2" clrIdx="0"/></p:cmAuthorLst>`],
    ['ppt/comments/comment1.xml', `<p:cmLst xmlns:p="${P}"><p:cm authorId="1" dt="${dated}" idx="1"><p:pos x="10" y="10"/><p:text>dated</p:text></p:cm><p:cm authorId="1" idx="2"><p:pos x="50" y="50"/><p:text>undated</p:text></p:cm></p:cmLst>`],
    [
      '[Content_Types].xml',
      (await zip.text('[Content_Types].xml')).replace('</Types>', '<Override PartName="/ppt/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml"/><Override PartName="/ppt/commentAuthors.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"/></Types>'),
    ],
  ])
  const core = 'docProps/core.xml'
  if (saved !== undefined && zip.has(core)) files.set(core, (await zip.text(core)).replace(/<dcterms:modified\b[^>]*>[^<]*<\/dcterms:modified>|(?=<\/cp:coreProperties>)/, `<dcterms:modified xmlns:dcterms="http://purl.org/dc/terms/">${saved}</dcterms:modified>`))
  else if (saved !== undefined) files.set(core, `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:modified>${saved}</dcterms:modified></cp:coreProperties>`)
  return rebuildZip(zip, files, PPTX)
}

/** the values of every time attribute of the comment parts */
async function times(blob: Blob, attr: string) {
  const zip = await ZipArchive.open(new BlobSource(blob))
  const parts = zip.list().filter((e) => /comment/i.test(e.name) && e.name.endsWith('.xml'))
  return (await Promise.all(parts.map(async (e) => [...(await zip.text(e.name)).matchAll(new RegExp(` ${attr}="([^"]*)"`, 'g'))].map((m) => m[1])))).flat()
}

describe('#349 a comment without a date is never written with an empty one', () => {
  test('a note of a workbook that is resolved and answered: no dT for it (the attribute is optional)', async () => {
    const { engine, list } = await openXlsx(await withNote())
    await engine.call('comments.set', [list[0].id, { ...list[0], done: true }])
    await engine.call('comments.set', ['{22222222-2222-4222-8222-222222222222}', { id: '{22222222-2222-4222-8222-222222222222}', parent: list[0].id, author: { name: 'Bob' }, time: '2026-11-07T09:05:00Z', text: 'Done' }])
    const out = (await engine.call('save', [])) as Blob
    expect(await times(out, 'dT')).toEqual(['2026-11-07T09:05:00.00'])
    const re = await openXlsx(out)
    expect(re.list.map((c) => c.time).sort()).toEqual(['', '2026-11-07T09:05:00Z'])
  })

  test('a time that is not one, handed in by a host, is not written either', async () => {
    const { engine, list } = await openXlsx(await withNote())
    await engine.call('comments.set', [list[0].id, { ...list[0], time: 'yesterday', done: true }])
    expect(await times((await engine.call('save', [])) as Blob, 'dT')).toEqual([])
  })

  for (const [given, written] of [
    ['2026-11-07T09:05Z', '2026-11-07T09:05:00'],
    ['2026-11-07 09:05:30+0700', '2026-11-07T09:05:30+07:00'],
    ['2026-11-07', '2026-11-07T00:00:00'],
    ['Sat, 07 Nov 2026 09:05:00 GMT', '2026-11-07T09:05:00'],
  ])
    test(`a time that can be read is kept, completed: ${given}`, async () => {
      const x = await openXlsx(await withNote())
      await x.engine.call('comments.set', [x.list[0].id, { ...x.list[0], time: given, done: true }])
      const out = (await x.engine.call('save', [])) as Blob
      expect(await times(out, 'dT')).toEqual([written.includes('+') ? written : `${written}.00`])
      const held = ((await x.engine.call('comments.list', [])) as DocComment[]).map((c) => c.time)
      expect((await openXlsx(out)).list.map((c) => c.time)).toEqual(held)

      const p = await openPptx(await classicDeck('2026-03-04T05:06:07Z'))
      const root = p.list.find((c) => c.text === 'dated')!
      await p.engine.call('comments.set', ['{66666666-6666-4666-8666-666666666666}', { id: '{66666666-6666-4666-8666-666666666666}', parent: root.id, author: { name: 'Bob' }, time: given, text: 'reply' }])
      expect(await times((await p.engine.call('save', [])) as Blob, 'created')).toContain(written.includes('+') ? written : `${written}.000`)
    })

  for (const given of ['2026-02-30T10:00:00Z', '2026-04-31', 'Mon, 30 Feb 2026 10:00:00 GMT'])
    test(`a day its month does not have is no time: ${given}`, async () => {
      const x = await openXlsx(await withNote())
      await x.engine.call('comments.set', [x.list[0].id, { ...x.list[0], time: given, done: true }])
      expect(await times((await x.engine.call('save', [])) as Blob, 'dT')).toEqual([])
      expect(((await x.engine.call('comments.list', [])) as DocComment[])[0].time).toBe('')
      // as a file says it: as of when the presentation was saved, like any other that cannot be read
      const p = await openPptx(await classicDeck('2026-03-04T05:06:07Z', given))
      expect(p.list.find((c) => c.text === 'dated')!.time).toBe('2026-03-04T05:06:07Z')
    })

  for (const [name, saved, shown, written] of [
    ['the time the file was saved', '2026-03-04T05:06:07Z', '2026-03-04T05:06:07Z', '2026-03-04T05:06:07.000'],
    ['no time, where the file does not say when it was saved', undefined, '', '1970-01-01T00:00:00.000'],
  ] as const)
    test(`a classic comment of a presentation (\`created\` is required): ${name}`, async () => {
      const src = await classicDeck(saved)
      const a = await openPptx(src)
      const of = (list: DocComment[], text: string) => list.find((c) => c.text === text)!
      expect(of(a.list, 'undated').time).toBe(shown)
      const root = of(a.list, 'dated')
      await a.engine.call('comments.set', ['{66666666-6666-4666-8666-666666666666}', { id: '{66666666-6666-4666-8666-666666666666}', parent: root.id, author: { name: 'Bob' }, time: '2026-11-07T09:01:00Z', text: 'reply' }])
      const out = (await a.engine.call('save', [])) as Blob
      expect((await times(out, 'created')).sort()).toEqual([written, '2026-01-02T03:04:05.000', '2026-11-07T09:01:00.000'].sort())
      // a copy that opens the saved file holds what this one holds
      expect((await openPptx(out)).list.map((c) => [c.text, c.time]).sort()).toEqual(((await a.engine.call('comments.list', [])) as DocComment[]).map((c) => [c.text, c.time]).sort())
    })
})
