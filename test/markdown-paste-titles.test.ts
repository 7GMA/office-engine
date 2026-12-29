/** A link or a picture copied from one Markdown file into another keeps its title (#541) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { unitsOfSource, type Run } from '../src/core/markdown/held'
import { parseSource } from '../src/core/markdown/blocks'
import type { Inline } from '../src/core/markdown/tree'
import { quoted, titleIn, titleMark } from '../src/core/markdown/titles'
import { opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'
import { load } from './docx-table-harness'

type D = Awaited<ReturnType<typeof load>>
const docs: D[] = []
afterEach(() => docs.splice(0).forEach((d) => d.close()))

async function open(src: string | Blob) {
  const d = await load(typeof src === 'string' ? new File([src], 'a.md') : src)
  docs.push(d)
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  return d
}
const text = async (d: D, md: string) => {
  const { saveMarkdown } = await import('../src/core/markdown/save')
  await d.settle()
  return saveMarkdown(md, d.st.blocks as Block[])
}
const clip = () => {
  const all = new Map<string, string>()
  return { files: [], setData: (t: string, x: string) => void all.set(t, x), getData: (t: string) => all.get(t) ?? '' } as unknown as DataTransfer
}
/** the clipboard with paragraph `pa` of `d` on it, from `o` */
function copied(d: D, pa = '0', o = 0, to?: number) {
  const c = clip()
  const p = d.ed.para(pa)!
  const s: Sel = { a: { pa, o }, f: { pa, o: to ?? plen(p.runs as RRun[]) } }
  d.ed.input.lastSel = s
  expect(d.ed.copy(s, c, false)).toBe(true)
  return c
}
async function pasteIn(d: D, c: DataTransfer, pa = '1', o?: number) {
  const at = { pa, o: o ?? plen(d.ed.para(pa)!.runs as RRun[]) }
  expect(d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), c)).toBe(true)
  await Bun.sleep(5)
  await d.settle()
}
const OTHER = 'to\n\nend\n'
/** `md` copied whole into another file, and that one saved */
async function across(md: string, other = OTHER) {
  const c = copied(await open(md))
  const d = await open(other)
  await pasteIn(d, c)
  return { ...(await text(d, other)), c, d }
}

test('the table of the issue', async () => {
  for (const [md, want] of [
    ['[site](http://e.example "Title")', '[site](http://e.example "Title")'],
    ['![logo](i/l.png "Title")', '![logo](i/l.png "Title")'],
    ['![logo][l]\n\n[l]: i/l.png "T"', '![logo](i/l.png "T")'],
    ['[site][l]\n\n[l]: http://e.example (T)', '[site](http://e.example "T")'],
    ['[![b](i/b.png "P")](http://e.example "L")', '[![b](i/b.png "P")](http://e.example "L")'],
    ['[![b](http://e.example/b.png "P")](http://e.example/b.png "L")', '[![b](http://e.example/b.png "P")](http://e.example/b.png "L")'],
    ['[http://e.example](http://e.example "T")', '[http://e.example](http://e.example "T")'],
    ['[a **b** c](http://e.example/ü?a=1&b=2 "T") d', '[a **b** c](http://e.example/ü?a=1&b=2 "T") d'],
    // (without one: as before)
    ['[site](http://e.example) and ![logo](i/l.png "")', '[site](http://e.example) and ![logo](i/l.png)'],
  ]) {
    const { text: t, lost } = await across(md)
    expect([t, lost]).toEqual([`to\n\nend${want}\n`, []])
  }
})

test('what a title may hold comes through: quotes, backslashes, signs of Markdown, other scripts; two lines are one', async () => {
  for (const [title, want] of [
    [`'say "hi"'`, 'say "hi"'],
    ['"a \\\\ b \\" c"', 'a \\ b " c'],
    ['"`x` $y$ <b> *z* _w_ | [q](r) &amp;amp;"', '`x` $y$ <b> *z* _w_ | [q](r) &amp;'],
    ['"Tiêu đề 標題 😀 ~50%~"', 'Tiêu đề 標題 😀 ~50%~'],
    ['"one\ntwo"', 'one two'],
  ]) {
    const { text: t } = await across(`[site](u.html ${title}) x \`c\` $`)
    const find = (list: Inline[]): string | undefined => list.map((n) => (n.t === 'link' ? n.title : undefined)).find(Boolean)
    const last = parseSource(t, true).blocks.at(-1) as { children: Inline[] }
    expect(find(last.children)).toBe(want)
  }
})

test('into a cell of a table, and out of one', async () => {
  const md = '| a | b |\n|---|---|\n| x |  |\n'
  const c = copied(await open('[site](http://e.example "a | b")'))
  const d = await open(md)
  await pasteIn(d, c, '0.1.1.0')
  const { text: t } = await text(d, md)
  expect(t).toContain('| x | [site](http://e.example "a \\| b") |')
  const from = await open(t)
  const again = await open(OTHER)
  await pasteIn(again, copied(from, '0.1.1.0'))
  expect((await text(again, OTHER)).text).toBe('to\n\nend[site](http://e.example "a | b")\n')
})

test('from file to file to file, and undone', async () => {
  const { d } = await across('[site](http://e.example "Title")')
  const c = copied(d, '1', 3)
  const third = await open(OTHER)
  await pasteIn(third, c)
  expect((await text(third, OTHER)).text).toBe('to\n\nend[site](http://e.example "Title")\n')
  third.ed.undo()
  expect((await text(third, OTHER)).text).toBe(OTHER)
  third.ed.redo()
  expect((await text(third, OTHER)).text).toBe('to\n\nend[site](http://e.example "Title")\n')
})

test('typed into the pasted link, or its picture with another alt text: the title stays; with another address it goes', async () => {
  const { d } = await across('[site](http://e.example "Title")')
  opInsert(d.ed, { a: { pa: '1', o: 5 }, f: { pa: '1', o: 5 } }, 'X')
  expect((await text(d, OTHER)).text).toBe('to\n\nend[siXte](http://e.example "Title")\n')
  const p = d.ed.para('1')!
  d.ed.replace(['1'], [{ ...p, runs: p.runs.map((r) => (r.t === 'text' && r.href ? { ...r, href: 'http://f.example' } : r)) }], d.ed.input.lastSel!)
  expect((await text(d, OTHER)).text).toBe('to\n\nend[siXte](http://f.example)\n')
})

test('two links side by side with one address and two titles stay two', async () => {
  expect((await across('[a](http://e.example "1")[b](http://e.example "2")')).text).toBe('to\n\nend[a](http://e.example "1")[b](http://e.example "2")\n')
})

test('in its own file a copy is written as the file has it', async () => {
  const md = `[site](http://e.example 'Title') ![logo][l]\n\nend\n\n[l]: i/l.png (T)\n`
  const d = await open(md)
  await pasteIn(d, copied(d))
  expect((await text(d, md)).text).toBe(`[site](http://e.example 'Title') ![logo][l]\n\nend[site](http://e.example 'Title') ![logo][l]\n\n[l]: i/l.png (T)\n`)
  expect(d.ed.para('1')!.runs.some((r) => /[lp]:/.test((r as { mk?: string }).mk ?? ''))).toBe(false)
})

describe('for others', () => {
  test('the clipboard has the title as HTML says it; a Word document takes the link without it', async () => {
    const c = copied(await open('[site](http://e.example "a \\"b\\" <c>") ![logo](i/l.png "P")'))
    expect(c.getData('text/html')).toContain('<a href="http://e.example" title="a &quot;b&quot; &lt;c&gt;">')
    expect(c.getData('text/html')).toContain(' title="P"')
    const word = await open(await bareDocx(para('x')))
    await pasteIn(word, c, '0')
    expect(await word.xml()).not.toMatch(/mdMark|%22|Title/)
  })
  test('the title of a link of a web page is left out, as before', async () => {
    const c = clip()
    c.setData('text/html', '<a href="http://e.example" title="Web">site</a>')
    const d = await open(OTHER)
    await pasteIn(d, c)
    expect((await text(d, OTHER)).text).toBe('to\n\nend[site](http://e.example)\n')
  })
  test('marks somebody made up: none, or a title and nothing else', async () => {
    const key = titleMark('l', 'http://e.example', 'x')!.split(':')[1]
    for (const [mark, want] of [
      [`l:${key}:%E0%A4`, ''],
      [`l:${key}:a%0A%0A%23%20b`, ' "a # b"'],
      [`l:${key}:a%22)%20%5Bx%5D(javascript:y`, ''],
      [`l:${key}:a%22)%20%5Bx%5D(y`, ' "a\\") [x](y"'],
      [`l:00000000:x`, ''],
    ]) {
      const c = clip()
      c.setData('text/html', `<a href="http://e.example"><span data-oe-mk="${mark}">site</span></a>`)
      const d = await open(OTHER)
      await pasteIn(d, c)
      expect((await text(d, OTHER)).text).toBe(`to\n\nend[site](http://e.example${want})\n`)
    }
  })
})

test('any title, written and read, is the same', () => {
  const PARTS = ['a', ' ', '"', '\\', '`', '$', '<', '>', '&amp;', '&', '|', '(', ')', '[', ']', '*', '_', '~', '!', 'é', '😀', "'", '#', ';', '%', '\\"', '$$', '<br>', '&#35;']
  let seed = 3
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let i = 0; i < 20000; i++) {
    const title = 'x' + Array.from({ length: rnd(12) }, () => PARTS[rnd(PARTS.length)]).join('') + 'y'
    expect(titleIn(titleMark('l', 'u', title), 'l', 'u')).toBe(title)
    for (const cell of [false, true]) {
      const link = `before $ [s](u${quoted(title, cell)}) after $ *`
      const nodes = parseSource(cell ? `| h |\n|---|\n| ${link} |\n` : link, true).blocks[0]
      const list = (nodes.t === 'table' ? nodes.rows[0][0] : (nodes as { children: Inline[] }).children) as Inline[]
      const l = list.find((n): n is Inline & { t: 'link' } => n.t === 'link')
      if (l?.title !== title) throw new Error(`${link} → ${JSON.stringify(list)}`)
    }
  }
})

test('the marks of a file, and its document, are as before', () => {
  const runs = (unitsOfSource('[a](u "T")').units[0] as unknown as { runs: Run[] }).runs
  expect(runs).toEqual([{ t: 'a', m: 0, href: 'u', mk: expect.stringMatching(/^[\da-f]{8}\.1$/) } as unknown as Run])
})

test('in a room the other one saves the title too', async () => {
  const c = copied(await open('[site](http://e.example "Title") ![logo](i/l.png "P")'))
  const hub = new CollabHub()
  const all = await Promise.all(
    ['A', 'B'].map(async (name) => {
      const e = await open(OTHER)
      registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
      return { ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => setTimeout(r, i < 10 ? 2 : 1))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev && !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  await quiet()
  await pasteIn(all[0], c)
  await quiet()
  for (const x of all) expect((await text(x, OTHER)).text).toBe('to\n\nend[site](http://e.example "Title") ![logo](i/l.png "P")\n')
  all.forEach((x) => x.collab.close())
})
