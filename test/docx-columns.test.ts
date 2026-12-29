/** Column breaks and columns of different widths in the model: edited, set to other columns, undone and saved (#323) */
import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, DocxMeta, EditResult, PageSetResult, Paragraph } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, table } from './docx-builder'

const COL = '<w:r><w:br w:type="column"/></w:r>'
const r = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`
const OWN = '<w:cols w:num="3" w:sep="1" w:space="720" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5760"/></w:cols>'
const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

async function open(body: string, sectPr = PAGE) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(await bareDocx(body, { sectPr }), {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const meta = events.filter((e) => e.event === 'docx:meta').pop()!.data as DocxMeta
  const xml = async () => new OpcPackage(await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
  return { engine, blocks, meta, xml }
}
const texts = (list: Block[]) => list.map((b) => (b as Paragraph).runs.map((x) => (x.t === 'text' || x.t === 'ref' ? x.text : '')).join(''))

test('a column break cuts a paragraph of the body in two, and is written as it was', async () => {
  const { engine, blocks, xml } = await open(`<w:p><w:pPr><w:spacing w:before="200"/><w:ind w:left="720" w:hanging="360"/></w:pPr>${r('one')}${COL}${r('two')}<w:r><w:br w:type="page"/></w:r>${r('three')}</w:p>`)
  const parts = blocks as Paragraph[]
  expect(texts(parts)).toEqual(['one', 'two', 'three'])
  expect(parts.map((p) => [!!p.pb, p.br?.col, p.ps.before, p.ps.indFirst, p.ps.indL])).toEqual([[false, undefined, 10, -18, 36], [true, true, undefined, undefined, 36], [true, undefined, 10, -18, 36]])
  const text = parts[1].runs[0] as Extract<Paragraph['runs'][number], { t: 'text' }>
  const res = (await engine.call('docx.edit', [{ anchor: parts[0].pid, list: [paraSpec([parts[0], { ...parts[1], edited: true, runs: [{ ...text, text: 'TWO' }] }, parts[2]])], want: true }])) as EditResult
  const now = Object.values(res.blocks).flat() as Paragraph[]
  expect(texts(now)).toEqual(['one', 'TWO', 'three'])
  expect(now.map((p) => p.br?.col)).toEqual([undefined, true, undefined])
  expect((await xml()).match(/<w:br w:type="\w+"\/>/g)).toEqual(['<w:br w:type="column"/>', '<w:br w:type="page"/>'])
})

test('a column break of a cell stays in its line', async () => {
  const { blocks } = await open(table([['a']]).replace('</w:p>', `${COL}${r('b')}</w:p>`))
  const cell = (blocks[0] as Extract<Block, { t: 'tbl' }>).rows[0].cells[0].blocks
  expect(texts(cell)).toEqual(['a\nb'])
})

test('columns of their own width: as many as have one; other columns set are equal, and undone they are as before', async () => {
  const { engine, meta, xml } = await open(para('a'), PAGE + OWN)
  const own = { cols: 2, colGap: 36, colOwn: [[144, 36], [288, 0]], colSep: true }
  expect(meta.page).toMatchObject(own)
  const three = (await engine.call('docx.page', [{ cols: 3 }])) as PageSetResult
  expect(three.page).toMatchObject({ cols: 3, colSep: true })
  expect(three.page.colOwn).toBeUndefined()
  expect(await xml()).toMatch(/<w:cols w:num="3" w:sep="1" w:space="720"\/>/)
  expect(((await engine.call('docx.page', [three.undo])) as PageSetResult).page).toMatchObject(own)
  // (the margins leave them as they are)
  expect(((await engine.call('docx.page', [{ ml: 36 }])) as PageSetResult).page).toMatchObject(own)
  expect(await xml()).toContain('<w:col w:w="2880" w:space="720"/><w:col w:w="5760"/>')
})
