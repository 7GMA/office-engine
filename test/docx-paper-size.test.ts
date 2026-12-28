/** Another paper size for a document with portrait and landscape sections (#758) */
import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { Block, DocxMeta, PageSet, PageSetResult } from '../src/core/docx/types'
import { sectionsOf } from '../src/core/docx/sections'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx, para } from './docx-builder'

const P = '<w:pgSz w:w="11906" w:h="16838"/>'
const L = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
const A4: PageSet = { w: 595.3, h: 841.9 }
const LETTER: PageSet = { w: 612, h: 792 }
const turn = (s: PageSet): PageSet => ({ w: s.h, h: s.w })

/** a document of sections with these `w:pgSz`, the last one the body's own */
async function open(sizes: string[] | Blob) {
  const file = sizes instanceof Blob ? sizes : await bareDocx(sizes.slice(0, -1).map((s, i) => para(`s${i}`, `<w:sectPr>${s}</w:sectPr>`)).join('') + para('end'), { sectPr: sizes.at(-1) || '<w:cols w:space="720"/>' })
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(file, {})
  await engine.call('docx.start', [])
  const blocks = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[])
  const meta = events.filter((e) => e.event === 'docx:meta').at(-1)!.data as DocxMeta
  const pages = (m: DocxMeta) => sectionsOf(blocks, m).map((s) => `${Math.round(s.page.w)}x${Math.round(s.page.h)}`)
  const save = async () => (await engine.call('save', [])) as Blob
  return {
    engine,
    save,
    asFile: pages(meta),
    /** sets the page: the sections as the view lays them out, and as the saved file has them */
    set: async (set: PageSet) => {
      const res = (await engine.call('docx.page', [set])) as PageSetResult
      const shown = pages({ ...meta, page: res.page, sects: res.sects })
      const again = await open(await save())
      expect(again.asFile).toEqual(shown)
      return { shown, undo: res.undo }
    },
  }
}
const tags = async (b: Blob) => [...(await (await ZipArchive.open(new BlobSource(b))).text('word/document.xml')).matchAll(/<w:pgSz[^>]*>/g)].map((m) => m[0])

describe('another paper size leaves each section portrait or landscape (#758)', () => {
  test('A4 to Letter: the landscape section in the middle stays landscape', async () => {
    const d = await open([P, L, P])
    const { shown, undo } = await d.set(LETTER)
    expect(shown).toEqual(['612x792', '792x612', '612x792'])
    expect(await tags(await d.save())).toEqual(['<w:pgSz w:w="12240" w:h="15840"/>', '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>', '<w:pgSz w:w="12240" w:h="15840"/>'])
    // undone: as the file was
    expect((await d.set(undo)).shown).toEqual(d.asFile)
    expect(await tags(await d.save())).toEqual([P, L, P])
  })

  test('the last section is the landscape one: the size comes turned, the others stay portrait', async () => {
    const d = await open([P, P, L])
    expect((await d.set(turn(LETTER))).shown).toEqual(['612x792', '612x792', '792x612'])
  })

  test('the pages turned: every section is, also with another paper after it; turned back, each is as in the file', async () => {
    const d = await open([P, L, P])
    const turned = await d.set(turn(A4))
    expect(turned.shown).toEqual(['842x595', '842x595', '842x595'])
    const letter = await d.set(turn(LETTER))
    expect(letter.shown).toEqual(['792x612', '792x612', '792x612'])
    expect((await d.set(letter.undo)).shown).toEqual(turned.shown)
    expect((await d.set(turned.undo)).shown).toEqual(d.asFile)
    // chosen again in the dialog, not undone: the author's own layout is back as well
    await d.set(turn(A4))
    expect((await d.set(A4)).shown).toEqual(['595x842', '842x595', '595x842'])
    // paper and direction in one change
    expect((await d.set(turn(LETTER))).shown).toEqual(letter.shown)
    expect((await (await open([P, P, L])).set(LETTER)).shown).toEqual(['612x792', '612x792', '612x792'])
  })

  test('saved, and another size after that', async () => {
    const d = await open([P, L, P])
    await d.set(LETTER)
    expect((await d.set(A4)).shown).toEqual(d.asFile)
    const again = await open(await (await d.set({ w: 612, h: 1008 }), d.save()))
    expect(again.asFile).toEqual(['612x1008', '1008x612', '612x1008'])
    expect((await again.set(LETTER)).shown).toEqual(['612x792', '792x612', '612x792'])
  })

  test('sizes a file can have: none, a landscape one written upright, a square, one value, a damaged one', async () => {
    const d = await open(['', '<w:pgSz w:w="11906" w:h="16838" w:orient="landscape"/>', '<w:pgSz w:w="10000" w:h="10000"/>', '<w:pgSz w:w="20000"/>', '<w:pgSz w:w="wide" w:h="11906"/>', P])
    expect((await d.set(LETTER)).shown).toEqual(['612x792', '792x612', '612x792', '792x612', '612x792', '612x792'])
    // the body names no size: a portrait Letter page
    expect((await (await open([L, ''])).set(A4)).shown).toEqual(['842x595', '595x842'])
  })

  test('margins or columns alone leave every size as it is; one side of the paper goes to the same side of a turned page', async () => {
    const d = await open([P, L, '<w:pgSz w:w="8391" w:h="11906"/>', P])
    expect((await d.set({ ml: 50, cols: 2 })).shown).toEqual(d.asFile)
    expect((await d.set({ w: 500 })).shown).toEqual(['500x842', '842x500', '500x842', '500x842'])
  })
})
