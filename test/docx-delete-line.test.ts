/** A line deleted whole leaves the paragraph after it as it is: a heading, an item, plain text (#1260) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, listParts } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const HEAD = '<w:pStyle w:val="H2"/>'
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const MID = '<w:jc w:val="center"/>'
const PAGE = '<w:pageBreakBefore/>'
const p = (text: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`
const cell = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`
const PARTS = {
  ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'),
  styles:
    '<w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
}

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  /** each paragraph: H a heading, * an item, ~ centered, ^ a page starts there; then its text. A table in brackets */
  const look = (b: Block): string => {
    if (b.t === 'tbl') return `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]`
    if (b.t !== 'p') return `<${b.t}>`
    return `${b.sid === 'H2' ? 'H' : ''}${b.marker ? '*' : ''}${b.ps.align ? '~' : ''}${b.pb ? '^' : ''} ${b.runs.map((r) => (r.t === 'text' ? r.text : '?')).join('')}`
  }
  const looks = () => st.blocks.map(look)
  return {
    client,
    st,
    ed,
    settle,
    looks,
    saved: async () => (await settle(), load(await client.call('save'))),
    /** puts the selection there, and does it */
    at: (s: Sel, act: (ed: DocxEditor, s: Sel) => void) => act(ed, (ed.input.lastSel = s)),
  }
}
type Doc = Awaited<ReturnType<typeof load>>
const open = async (body: string) => load(await bareDocx(body, PARTS))
const sel = (pa: string, a: number, end = pa, b = a): Sel => ({ a: { pa, o: a }, f: { pa: end, o: b } })
const del = (pa: string, o = 0) => (d: Doc) => d.at(sel(pa, o), opDeleteForward)
const back = (pa: string, o = 0) => (d: Doc) => d.at(sel(pa, o), opBackspace)
const cut = (pa: string, a: number, end: string, b: number) => (d: Doc) => d.at(sel(pa, a, end, b), opDelete)
const enter = (pa: string, o: number) => (d: Doc) => d.at(sel(pa, o), opEnter)

const PLAN = p('We meet.') + p('') + p('Schedule', HEAD) + p('Monday.') + p('Places', HEAD) + p('Room four.')

describe('a line deleted whole: the paragraph after it is as it was', () => {
  test.each<[string, string, ((d: Doc) => void)[], string[]]>([
    ['Delete in the empty line above a heading', PLAN, [del('1')], [' We meet.', 'H Schedule', ' Monday.', 'H Places', ' Room four.']],
    ['Backspace at the start of the heading', PLAN, [back('2')], [' We meet.', 'H Schedule', ' Monday.', 'H Places', ' Room four.']],
    ['Shift+Down and Delete in the empty line', PLAN, [cut('1', 0, '2', 0)], [' We meet.', 'H Schedule', ' Monday.', 'H Places', ' Room four.']],
    ['a triple click on a heading, and Delete', PLAN, [cut('4', 0, '5', 0)], [' We meet.', ' ', 'H Schedule', ' Monday.', ' Room four.']],
    ['the same with the command of the menu', PLAN, [(d) => d.at(sel('4', 0, '5', 0), (ed) => ed.deleteSelection())], [' We meet.', ' ', 'H Schedule', ' Monday.', ' Room four.']],
    ['several lines', PLAN, [cut('1', 0, '4', 0)], [' We meet.', 'H Places', ' Room four.']],
    ['an item below an empty line', p('a') + p('') + p('one', ITEM) + p('two', ITEM), [del('1')], [' a', '* one', '* two']],
    ['an empty item above plain text', p('one', ITEM) + p('', ITEM) + p('plain'), [back('2')], ['* one', ' plain']],
    ['a centered line, then once more: joined to the text before it', p('a') + p('') + p('mid', MID), [back('2'), back('1')], [' amid']],
    ['an empty heading below an empty line', p('a') + p('') + p('', HEAD), [back('2')], [' a', 'H ']],
    ['in a cell', cell(p('') + p('Head', HEAD)) + p('z'), [back('0.0.0.1')], ['[H Head]', ' z']],
    ['a table with the heading before it', p('Head', HEAD) + cell(p('c')) + p('plain'), [cut('0', 0, '2', 0)], [' plain']],
    ['a page begins at the paragraph after it', p('a') + p('') + p('Head', HEAD + PAGE), [back('2')], [' a', 'H^ Head']],
    ['a page began at the empty line', p('a') + p('', PAGE) + p('Head', HEAD), [back('2')], [' a', 'H Head']],
  ])('%s', async (_, body, acts, want) => {
    const d = await open(body)
    const was = d.looks()
    for (const act of acts) act(d)
    await d.settle()
    expect(d.looks()).toEqual(want)
    expect((await d.saved()).looks()).toEqual(want)
    for (const _ of acts) d.ed.undo()
    await d.settle()
    expect(d.looks()).toEqual(was)
    expect((await d.saved()).looks()).toEqual(was)
    for (const _ of acts) d.ed.redo()
    await d.settle()
    expect(d.looks()).toEqual(want)
  })

  test.each<[string, string, ((d: Doc) => void)[], string[]]>([
    ['text joined to the text before it has the look of that', p('one') + p('Head', HEAD), [back('1')], [' oneHead']],
    ['a part of the heading left', p('Head', HEAD) + p('plain'), [cut('0', 2, '1', 0)], ['H Heplain']],
    ['a part of the next one taken too', p('Head', HEAD) + p('plain'), [cut('0', 0, '1', 2)], ['H ain']],
    ['all of both', p('Head', HEAD) + p('plain'), [cut('0', 0, '1', 5)], ['H ']],
    ['typed over it (#661)', p('Head', HEAD) + p('plain'), [(d) => d.at(sel('0', 0, '1', 0), (ed, s) => opInsert(ed, s, 'X'))], ['H X', ' plain']],
    ['Enter before a heading, and Backspace', p('one') + p('Head', HEAD + PAGE), [enter('1', 0), back('2')], [' one', 'H^ Head']],
    ['an empty line that ends a section', p('one') + p('', '<w:sectPr/>') + p('Head', HEAD), [back('2')], [' one', ' ', '<sect>', 'H Head']],
  ])('as before: %s', async (_, body, acts, want) => {
    const d = await open(body)
    for (const act of acts) act(d)
    await d.settle()
    expect(d.looks()).toEqual(want)
    expect((await d.saved()).looks()).toEqual(want)
  })

  test('typed after it: like the text there, not like the line that is gone', async () => {
    const red = '<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>Head</w:t></w:r>'
    for (const head of [red, `<w:sdt><w:sdtPr/><w:sdtContent>${red}</w:sdtContent></w:sdt>`]) {
      const d = await open(`<w:p><w:pPr>${HEAD}</w:pPr>${head}</w:p>${p('plain')}`)
      cut('0', 0, '1', 0)(d)
      d.at(sel('0', 0), (ed, s) => opInsert(ed, s, 'x'))
      for (const x of [d, await d.saved()]) {
        const [line] = x.st.blocks
        expect(line.t === 'p' && line.runs.map((r) => (r.t === 'text' ? [r.text, r.s.b, r.s.color] : []))).toEqual([['xplain', undefined, undefined]])
      }
    }
  })

  test('the bookmarks of the line stay in the file, and those of the heading on its text', async () => {
    const mark = (id: number, name: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`
    const d = await open(p('a') + `<w:p>${mark(1, 'gone')}<w:bookmarkEnd w:id="1"/></w:p><w:p><w:pPr>${HEAD}</w:pPr>${mark(2, 'toc')}<w:r><w:t>Head</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>`)
    back('2')(d)
    await d.settle()
    const { ZipArchive } = await import('../src/core/zip')
    const { BlobSource } = await import('../src/core/source')
    const xml = await (await ZipArchive.open(new BlobSource(await d.client.call('save')))).text('word/document.xml')
    expect(xml).toContain('w:name="gone"')
    expect(xml).toMatch(/<w:pStyle w:val="H2"\/><\/w:pPr>.*w:name="toc"\/><w:r>(<w:rPr><\/w:rPr>)?<w:t[^>]*>Head<\/w:t><\/w:r><w:bookmarkEnd w:id="2"\/>/)
  })
})

/** a repeatable random number below `n` */
const dice = (seed: number) => (n: number) => {
  seed = (Math.imul(seed ^ (seed >>> 15), 0x2c1b3c6d) + 0x9e3779b9) | 0
  return ((seed ^ (seed >>> 13)) >>> 0) % n
}

test('made-up documents: lines deleted whole, against a plain list of lines; tracked and accepted the same', async () => {
  let changed = 0
  for (let seed = 1; seed <= Number(process.env.SEEDS ?? 60); seed++) {
    const of = dice(seed)
    const kinds = ['', '', HEAD, ITEM, MID]
    const body = Array.from({ length: 4 + of(4) }, (_, i) => p(of(3) ? `t${i}` : '', kinds[of(5)])).join('')
    const [d, t] = [await open(body), await open(body)]
    t.ed.setTracking(true)
    const was = d.looks()
    const want = [...was]
    const empty = (i: number) => /^\S* $/.test(want[i])
    /** the lines tracked as deleted stay on the page: where line `i` is there */
    const there = was.map((_, i) => i)
    let steps = 0
    for (let k = 0; k < 3; k++) {
      const i = of(want.length - 1)
      const n = empty(i) && of(2) ? 1 : 1 + of(want.length - 1 - i)
      const how = n === 1 && empty(i) ? of(want[i + 1].includes('*') ? 1 : 2) : 2
      // (a tracked deletion before it is passed over by a key: the selection says what is meant)
      cut(String(there[i]), 0, String(there[i + n]), 0)(t)
      ;[del(String(i)), back(String(i + 1)), cut(String(i), 0, String(i + n), 0)][how](d)
      if (want[i].split(' ')[0] !== want[i + n].split(' ')[0]) changed++
      want.splice(i, n)
      there.splice(i, n)
      steps++
      if (want.length < 2) break
    }
    await Promise.all([d.settle(), t.settle()])
    const say = `seed ${seed}`
    expect([say, d.looks()]).toEqual([say, want])
    expect([say, (await d.saved()).looks()]).toEqual([say, want])
    for (let k = 0; k < steps; k++) d.ed.undo()
    expect([say, d.looks()]).toEqual([say, was])
    const [yes, no] = [await t.saved(), await t.saved()]
    await yes.ed.reviewAll(true)
    await no.ed.reviewAll(false)
    expect([say, yes.looks()]).toEqual([say, want])
    expect([say, no.looks()]).toEqual([say, was])
  }
  expect(changed).toBeGreaterThan(40)
})

test('in a room: one deletes the empty line, others write in the heading and in that line; nothing is lost, all copies are equal', async () => {
  for (const order of [[0, 1, 2], [2, 1, 0], [1, 0, 2], [0, 2, 1]]) {
    const hub = new CollabHub()
    const all: (Doc & { collab: ReturnType<typeof startCollab> })[] = []
    for (const name of ['A', 'B', 'C']) {
      const x = await open(p('one') + p('') + p('Head', HEAD) + p('plain'))
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      all.push({ ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) })
    }
    const same = async () => {
      for (let i = 0; i < 1500; i++) {
        await Bun.sleep(2)
        await Promise.all(all.map((c) => c.collab.session.idle()))
        if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy && c.collab.session.rev === all[0].collab.session.rev)) return
      }
      throw new Error('did not settle')
    }
    await same()
    const steps = [
      () => back('2')(all[0]),
      () => all[1].at(sel('2', 4), (ed, s) => opInsert(ed, s, '!')),
      () => all[2].at(sel('1', 0), (ed, s) => opInsert(ed, s, 'Q')),
    ]
    for (const i of order) steps[i]()
    await same()
    const now = all[0].looks()
    for (const x of all) expect(x.looks()).toEqual(now)
    expect(now.join('|')).toMatch(/^ one\|.*Q.*Head!\| plain$/)
    for (const x of all) expect((await x.saved()).looks()).toEqual(now)
    all[0].ed.undo()
    await same()
    for (const x of all) expect(x.looks()).toEqual(all[0].looks())
    for (const x of all) x.collab.close()
  }
})
