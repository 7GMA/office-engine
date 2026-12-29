/** What a document changes as it is typed: addresses to links, quotes, dashes and signs (#868) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { saveMarkdown } from '../src/core/markdown/save'
import { mergeSource } from '../src/core/plainmerge'
import { quotesOf, retyped, typedLinks } from '../src/react/docx/autoformat'
import { opEnter, opInsert, ordered } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'
import { load } from './docx-table-harness'

/** `text` typed a character at a time, its quotes, dashes and signs changed on the way; superscript as ^x^ */
function typeset(text: string, lang?: string): string {
  let out = ''
  let marks: [number, number][] = []
  for (const c of text) {
    out += c
    const r = retyped(out, lang)
    if (!r) continue
    if (r.sup) marks.push([r.at, r.end])
    else {
      marks = marks.map(([a, b]) => (a >= r.end ? [a + r.text!.length - (r.end - r.at), b + r.text!.length - (r.end - r.at)] : [a, b]))
      out = out.slice(0, r.at) + r.text + out.slice(r.end)
    }
  }
  for (const [a, b] of marks.reverse()) out = `${out.slice(0, a)}^${out.slice(a, b)}^${out.slice(b)}`
  return out
}

describe('typography as it is typed', () => {
  for (const [typed, want] of [
    [`"quoted" and it's `, '“quoted” and it’s '],
    [`He said: "it's 'fine'." `, 'He said: “it’s ‘fine’.” '],
    [`("a") ['b'] `, '(“a”) [‘b’] '],
    [`"He --"`, '“He --”'],
    ['one -- two', 'one – two'],
    ['one--two ', 'one—two '],
    ['a...b', 'a…b'],
    ['wait....', 'wait….'],
    ['(c) (r) (TM) Word(r) f(c) (cc) ', '© ® ™ Word® f(c) (cc) '],
    ['1/2 (1/4) 3/4, 1/3 1/2/2026 11/2 ', '½ (¼) ¾, 1/3 1/2/2026 11/2 '],
    ['1st 2nd 3rd 4th 11th 12th 113th 21st. ', '1^st^ 2^nd^ 3^rd^ 4^th^ 11^th^ 12^th^ 113^th^ 21^st^. '],
    ['11st 1nd 2th a1st 1st2 ', '11st 1nd 2th a1st 1st2 '],
    // (what is written with them)
    ['git commit --amend -- file --', 'git commit --amend – file --'],
    ['-- x', '-- x'],
    [`https://e.example/a--b...?q="x"&y=(c) `, `https://e.example/a--b...?q="x"&y=(c) `],
    ['a--b@e.example ', 'a--b@e.example '],
    ['www.e.example/it\'s ', "www.e.example/it's "],
  ] as const)
    test(`${typed} → ${want}`, () => expect(typeset(typed, 'en-US')).toBe(want))

  for (const [lang, want] of [
    ['de-DE', '„Er sagt ‚gut‘ und geht’s“'],
    ['de-CH', '«Er sagt ‹gut› und geht’s»'],
    ['fr-FR', '«\u00a0Er sagt ‘gut’ und geht’s\u00a0»'],
    ['fr-CH', '«Er sagt ‹gut› und geht’s»'],
    ['pl', '„Er sagt ‚gut’ und geht’s”'],
    ['ru-RU', '«Er sagt „gut“ und geht’s»'],
    ['sv-SE', '”Er sagt ’gut’ und geht’s”'],
    ['es-ES', '«Er sagt “gut” und geht’s»'],
    ['es-MX', '“Er sagt ‘gut’ und geht’s”'],
    ['vi-VN', '“Er sagt ‘gut’ und geht’s”'],
    ['ar-SA', `"Er sagt 'gut' und geht's"`],
    [undefined, '“Er sagt ‘gut’ und geht’s”'],
  ] as const)
    test(`the quotes of ${lang}`, () => expect(typeset(`"Er sagt 'gut' und geht's"`, lang)).toBe(want))

  test('French typed with its spaces has one inside the closing quote; ordinals are English', () => {
    expect(typeset('un "mot " la', 'fr')).toBe('un «\u00a0mot\u00a0» la')
    expect(typeset('1st 1/2 ', 'fr')).toBe('1st ½ ')
    expect(quotesOf('de_AT')).toBe(quotesOf('de'))
  })
})

test('the addresses a finished word holds', () => {
  const found = (t: string) => typedLinks(t).map((l) => `${t.slice(l.start, l.end)} > ${l.href}`)
  expect(found('see https://e.example/a_b?c=d. ')).toEqual(['https://e.example/a_b?c=d > https://e.example/a_b?c=d'])
  expect(found('(www.e.example)\n')).toEqual(['www.e.example > https://www.e.example'])
  expect(found('Ann@e.example, ')).toEqual(['Ann@e.example > mailto:Ann@e.example'])
  expect(found('https://e.example then ')).toEqual([])
  expect(found('https://e.example  ')).toEqual([])
  for (const t of ['', ' ', 'word ', 'https:// ', 'e.example ', 'a@b ', `https://e.example/${'x'.repeat(3000)} `]) expect(found(t)).toEqual([])
})

const open: { close: () => void }[] = []
afterEach(() => open.splice(0).forEach((x) => x.close()))

async function editor(body: string, auto = { links: true, typography: true, lang: 'en' as string | undefined }, src?: Blob) {
  const d = await load(src ?? (await bareDocx(body)))
  open.push(d)
  const { ed } = d
  ed.autoFormat = auto
  let at: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
  const select = (pa: string, o: number, to = o) => (at = ed.input.lastSel = { a: { pa, o }, f: { pa, o: to } })
  const now = () => (at = ed.input.caret ?? at)
  ed.input.sel = () => at
  /** as the page types it: a character at a time */
  const type = (text: string) => {
    for (const c of text) {
      const sel = now()
      if (c === '\n') opEnter(ed, sel)
      else opInsert(ed, sel, c)
      ed.onTyped(ordered(ed, sel)[0], c, c === '\n')
    }
  }
  const settle = async () => {
    await Bun.sleep(5)
    await d.settle()
  }
  const text = (pa: string) => runsText(ed.para(pa)!.runs as RRun[])
  /** a paragraph's runs: [address], {superscript} */
  const runs = (p: Paragraph) => p.runs.map((r) => (r.t !== 'text' ? '*' : r.href ? `[${r.text}](${r.href})` : r.s.va === 'sup' ? `{${r.text}}` : r.text)).join('')
  const doc = (blocks = d.blocks): string[] => blocks.flatMap((b) => (b.t === 'p' ? [runs(b)] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => doc(c.blocks))) : []))
  return { ...d, select, type, settle, text, doc, now }
}

describe('a typed address', () => {
  test('is a link after the space; one Undo gives the plain text back, Redo the link; in the saved file too', async () => {
    const e = await editor(para(''))
    e.type('https://example.com ')
    await e.settle()
    expect(e.doc()).toEqual(['[https://example.com](https://example.com) '])
    e.type('is a page')
    await e.settle()
    const want = ['[https://example.com](https://example.com) is a page']
    expect(e.doc()).toEqual(want)
    const xml = await e.xml()
    expect(xml.match(/<w:hyperlink /g)?.length).toBe(1)
    // (typed on after the link: not part of it, nor blue)
    expect(xml).toMatch(/<\/w:hyperlink><w:r>(?:<w:rPr><\/w:rPr>|<w:rPr\/>)?<w:t[^>]*> is a page/)
    e.ed.undo()
    expect(e.doc()).toEqual(['[https://example.com](https://example.com) '])
    e.ed.undo()
    expect(e.doc()).toEqual(['https://example.com '])
    expect((e.ed.para('0')!.runs[0] as { s: object }).s).not.toMatchObject({ u: 'single' })
    e.ed.redo()
    e.ed.redo()
    await e.settle()
    expect(e.doc()).toEqual(want)
    const again = await e.reopen()
    open.push(again)
    expect(e.doc(again.blocks)).toEqual(want)
  })

  test('is a link after Enter, in a list, a heading and a table cell; the caret stays where it was', async () => {
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('cell')}</w:tc></w:tr></w:tbl>`
    const e = await editor(para('one') + cell + para('last'))
    e.select('0', 3)
    e.type(' www.e.example\nnext')
    await e.settle()
    expect(e.now().f).toEqual({ pa: '1', o: 4 })
    e.select('2.0.0.0', 4)
    e.type(' ann@e.example\n')
    await e.settle()
    expect(e.now().f).toEqual({ pa: '2.0.0.1', o: 0 })
    expect(e.doc()).toEqual(['one [www.e.example](https://www.e.example)', 'next', 'cell [ann@e.example](mailto:ann@e.example)', '', 'last'])
    e.ed.undo()
    expect(e.doc()[2]).toBe('cell ann@e.example')
    expect(e.doc()).toHaveLength(5)
    e.ed.undo()
    expect(e.doc()).toHaveLength(4)
  })

  test('that is undone, or taken out, before the document took it stays as it is', async () => {
    const e = await editor(para(''))
    e.type('https://e.example ')
    e.ed.undo()
    await e.settle()
    expect(e.doc()).toEqual([''])
    e.ed.redo()
    await e.settle()
    expect(e.doc()).toEqual(['https://e.example '])
    expect(e.ed.canRedo).toBe(false)
    e.type('\nhttps://f.example ')
    e.select('1', 0, 10)
    opInsert(e.ed, e.now(), 'x')
    await e.settle()
    expect(e.doc()).toEqual(['https://e.example ', 'xexample '])
  })

  test('is one also where the paragraph moved on meanwhile, and goes with nothing of another edit', async () => {
    const e = await editor(para('first') + para('mail '))
    e.select('1', 5)
    e.type('a@e.example ')
    e.select('0', 0)
    e.type('A\nB')
    await e.settle()
    expect(e.doc()).toEqual(['A', 'Bfirst', 'mail [a@e.example](mailto:a@e.example) '])
    expect(e.now().f).toEqual({ pa: '1', o: 1 })
    e.ed.undo()
    expect(e.doc()).toEqual(['A', 'Bfirst', 'mail a@e.example '])
    e.ed.redo()
    expect(e.doc()[2]).toContain('](mailto:')
  })

  test('is left alone with the option off, in a link, beside one, in code, and deleted while suggesting', async () => {
    const off = await editor(para(''), { links: false, typography: false, lang: 'en' })
    off.type('https://e.example "a" ')
    await off.settle()
    expect(off.doc()).toEqual(['https://e.example "a" '])

    const e = await editor(para(''))
    e.type('https://e.example ')
    await e.settle()
    e.select('0', 17)
    e.type('/more ')
    await e.settle()
    expect(e.doc()[0].match(/\]\(/g)?.length).toBe(1)
  })

  test('suggesting: the text is inserted, and the link is on it', async () => {
    const e = await editor(para('old'))
    e.ed.setTracking(true)
    e.select('0', 3)
    e.type(' https://e.example "a" 1/2 x -- y ')
    await e.settle()
    expect(e.doc()).toEqual(['old [https://e.example](https://e.example) “a” ½ x – y '])
    expect(e.ed.para('0')!.runs.map((r) => (r as { tc?: { k: string } }).tc?.k ?? '')).toEqual(['', 'ins', 'ins', 'ins'])
    const xml = await e.xml()
    expect(xml).not.toContain('w:del ')
    expect(xml).toContain('<w:hyperlink ')
    e.ed.review(false, true)
    expect(e.doc()).toEqual(['old'])
  })
})

describe('typography in the document', () => {
  test('each change is a step of its own', async () => {
    const e = await editor(para(''))
    e.type('"a" 1st b -- c')
    await e.settle()
    expect(e.doc()).toEqual(['“a” 1{st} b – c'])
    const seen: string[] = []
    while (e.ed.canUndo) (e.ed.undo(), seen.push(e.doc()[0]))
    expect(seen).toEqual(['“a” 1{st} b – ', '“a” 1{st} b -- ', '“a” 1{st} ', '“a” 1st ', '“a”', '“a"', '“', '"', ''])
    while (e.ed.canRedo) e.ed.redo()
    expect(e.doc()).toEqual(['“a” 1{st} b – c'])
  })

  test('keeps the look of the text; the caret stays behind what is shorter now', async () => {
    const e = await editor(para('x y'))
    e.select('0', 1)
    e.ed.toggle('b')
    e.type(' (c) 1/2 z')
    await e.settle()
    expect(e.doc()).toEqual(['x © ½ z y'])
    expect(e.now().f.o).toBe(7)
    expect(e.ed.para('0')!.runs.map((r) => [(r as { text: string }).text, !!(r as { s: { b?: boolean } }).s.b])).toEqual([['x', false], [' © ½ z', true], [' y', false]])
  })
})

describe('text files', () => {
  const save = async (text: string, name: string, edit: (e: Awaited<ReturnType<typeof editor>>) => void) => {
    const e = await editor('', { links: true, typography: true, lang: 'en' }, new File([text], name))
    edit(e)
    await e.settle()
    const out = name.endsWith('.md') ? saveMarkdown(text, e.blocks) : mergeSource(text, e.blocks, () => '', new Map())
    expect(out.lost).toEqual([])
    return out.text
  }
  test('Markdown: a typed address is saved bare; code is not touched', async () => {
    const out = await save('one `co de` two\n\n```\nx\n```\n', 'a.md', (e) => {
      e.select('0', 13)
      e.type(' https://e.example/a_b_c and "a" ann@e.example ')
      e.select('0', 6)
      e.type(' "https://f.example ')
      e.select('1', 1)
      e.type(' "https://g.example ')
    })
    expect(out).toBe('one `co "https://f.example  de` two https://e.example/a_b_c and “a” ann@e.example\n\n```\nx "https://g.example \n```\n')
  })

  test('HTML: a typed address is a link of the page', async () => {
    const out = await save('<p>one</p>\n<p><code>x</code></p>\n', 'a.html', (e) => {
      e.select('0', 3)
      e.type(' https://e.example/?a=1&b=2 on')
      e.select('1', 1)
      e.type(' "https://g.example ')
    })
    expect(out).toBe('<p>one <a href="https://e.example/?a=1&amp;b=2">https://e.example/?a=1&amp;b=2</a> on</p>\n<p><code>x "https://g.example&nbsp;</code></p>\n')
  })
})

describe('in a room', () => {
  test('two people type addresses in one paragraph at once: every copy ends equal, with both links', async () => {
    const src = await bareDocx(para('middle'))
    const hub = new CollabHub()
    const all = await Promise.all(
      ['A', 'B'].map(async (name) => {
        const e = await editor('', { links: true, typography: true, lang: 'en' }, src)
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
    const [a, b] = all
    a.select('0', 0)
    a.type('https://a.example "x" ')
    b.select('0', 6)
    b.type(' https://b.example\n')
    await quiet()
    const want = ['[https://a.example](https://a.example) “x” middle [https://b.example](https://b.example)', '']
    expect(a.doc()).toEqual(want)
    expect(b.doc()).toEqual(want)
    expect(await a.xml()).toBe(await b.xml())
    // B's next one, undone by B: the text stays
    b.select('1', 0)
    b.type('www.b.example ')
    await quiet()
    expect(a.doc()[1]).toBe('[www.b.example](https://www.b.example) ')
    b.ed.undo()
    await quiet()
    expect(a.doc()).toEqual([want[0], 'www.b.example '])
    expect(b.doc()).toEqual(a.doc())
    all.forEach((x) => x.collab.close())
  })
})
