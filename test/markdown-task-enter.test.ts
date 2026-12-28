/** Enter in a task list of a Markdown file makes a task item, and the save writes its box (#842). */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { saveMarkdown } from '../src/core/markdown/save'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const settled = async () => {
    for (let i = 0; i < 3; i++) await new Promise((r) => setTimeout(r, 5))
    await client.call('dirty')
  }
  return { client, st, ed, settled }
}
type Doc = Awaited<ReturnType<typeof load>>
const open = (md: string, name = 'a.md') => load(new File([md], name))
const lines = (d: Doc) => d.st.blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : '?'))
const at = (pa: number, a: number, z = a, to = pa): Sel => ({ a: { pa: String(pa), o: a }, f: { pa: String(to), o: z } })
/** Enter, then `text` where the caret is; that place */
function enter(d: Doc, sel: Sel, text = ''): Sel {
  let now: Sel = sel
  const replace = d.ed.replace.bind(d.ed)
  d.ed.replace = (pas, next, s, opts) => ((now = (replace(pas, next, s, opts) as Sel | undefined) ?? s), now)
  opEnter(d.ed, sel)
  if (text) opInsert(d.ed, now, text)
  d.ed.replace = replace
  return now
}
/** `sel` in the document of `md`, Enter, `text`: what is saved */
async function saved(md: string, sel: Sel, text = 'new') {
  const d = await open(md)
  enter(d, sel, text)
  await d.settled()
  const out = saveMarkdown(md, d.st.blocks)
  expect(out.lost).toEqual([])
  return out.text
}

const MD = '- [ ] one\n- [x] two\n'

describe('Enter in a task item', () => {
  test('the issue: at the end of the last item', async () => {
    expect(await saved(MD, at(1, 5), 'three')).toBe('- [ ] one\n- [x] two\n- [ ] three\n')
  })

  test('in the middle, and before the text: the item keeps its own box', async () => {
    expect(await saved(MD, at(0, 5), '')).toBe('- [ ] one\n- [ ] \n- [x] two\n')
    expect(await saved(MD, at(1, 3), '')).toBe('- [ ] one\n- [x] t\n- [ ] wo\n')
    for (const o of [0, 1, 2]) {
      const d = await open(MD)
      const now = enter(d, at(1, o))
      expect(lines(d)).toEqual(['☐ one', '☐ ', '☑ two'])
      expect(now).toEqual(at(2, 2))
    }
  })

  test('numbered, nested, in a quote, with bold text', async () => {
    expect(await saved('1. [x] one\n2. [ ] two\n', at(1, 5))).toBe('1. [x] one\n2. [ ] two\n3. [ ] new\n')
    expect(await saved('- [ ] one\n  - [x] in\n- [ ] two\n', at(1, 4))).toBe('- [ ] one\n  - [x] in\n  - [ ] new\n- [ ] two\n')
    expect(await saved('> - [x] one\n', at(0, 5))).toBe('> - [x] one\n> - [ ] new\n')
    expect(await saved('- [x] a **bold**\n', at(0, 5))).toBe('- [x] a **b**\n- [ ] new**old**\n')
  })

  test('with a selection: its text goes', async () => {
    expect(await saved(MD, at(0, 3, 4))).toBe('- [ ] o\n- [ ] newe\n- [x] two\n')
    expect(await saved(MD, at(0, 3, 3, 1))).toBe('- [ ] o\n- [ ] newwo\n')
  })

  test('in an item with nothing but its box: a level out, then out of the list', async () => {
    const d = await open('- [ ] one\n  - [ ] in\n')
    const first = enter(d, at(1, 4))
    expect(lines(d)).toEqual(['☐ one', '☐ in', '☐ '])
    const second = enter(d, first)
    await d.settled()
    expect(lines(d)).toEqual(['☐ one', '☐ in', '☐ '])
    expect(second).toEqual(at(2, 2))
    enter(d, second, 'after')
    await d.settled()
    expect(lines(d)).toEqual(['☐ one', '☐ in', 'after'])
    // (still under the first item, as after a plain list)
    expect(saveMarkdown('- [ ] one\n  - [ ] in\n', d.st.blocks).text).toBe('- [ ] one\n  - [ ] in\n\n  after\n')
  })

  test('each Enter is one step to undo and to redo', async () => {
    const d = await open(MD)
    const now = enter(d, at(1, 5))
    enter(d, now)
    expect(lines(d)).toEqual(['☐ one', '☑ two', ''])
    d.ed.undo()
    expect(lines(d)).toEqual(['☐ one', '☑ two', '☐ '])
    d.ed.undo()
    expect(lines(d)).toEqual(['☐ one', '☑ two'])
    expect(d.ed.canUndo).toBe(false)
    d.ed.redo()
    d.ed.redo()
    expect(lines(d)).toEqual(['☐ one', '☑ two', ''])
  })

  test('with changes tracked', async () => {
    const d = await open(MD)
    d.ed.tracking = true
    const now = enter(d, at(1, 3), 'x')
    expect(lines(d)).toEqual(['☐ one', '☑ t', '☐ xwo'])
    expect(now).toEqual(at(2, 3))
    await d.settled()
    expect(saveMarkdown(MD, d.st.blocks).text).toBe('- [ ] one\n- [x] t\n- [ ] xwo\n')
  })

  test('in a room: the others get the box', async () => {
    const hub = new CollabHub()
    const all = await Promise.all(['A', 'B'].map(async (name) => {
      const x = await open(MD)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }))
    const until = async (ok: () => boolean) => {
      for (let i = 0; i < 1000 && !ok(); i++) await new Promise((r) => setTimeout(r, 2))
    }
    await until(() => all.every((x) => x.collab.status === 'live'))
    enter(all[0], at(0, 5), 'mine')
    opInsert(all[1].ed, at(1, 5), '!')
    const want = ['☐ one', '☐ mine', '☑ two!']
    await until(() => all.every((x) => lines(x).join() === want.join()))
    expect(all.map(lines)).toEqual([want, want])
    all.forEach((x) => (x.collab.close(), x.client.destroy()))
  })
})

describe('Enter elsewhere is as it was', () => {
  test('a plain list, a paragraph that begins with a box, a box typed inside a text', async () => {
    expect(await saved('- one\n', at(0, 3))).toBe('- one\n- new\n')
    expect(await saved('☐ one\n', at(0, 5))).toBe('☐ one\n\nnew\n')
    expect(await saved('- a ☐ b\n', at(0, 5))).toBe('- a ☐ b\n- new\n')
  })

  test('a plain bullet with nothing in it ends the list', async () => {
    const d = await open('- one\n')
    enter(d, enter(d, at(0, 3)), 'after')
    await d.settled()
    expect(lines(d)).toEqual(['one', 'after'])
    expect(saveMarkdown('- one\n', d.st.blocks).text).toBe('- one\n\n  after\n')
  })

  test('a list of a Word file with ☐ as its text', async () => {
    const d = await load(await bareDocx(para('☐ one')))
    d.ed.setPara({ list: 'bullet' }, {}, at(0, 0))
    await d.settled()
    enter(d, at(0, 5))
    expect(lines(d)).toEqual(['☐ one', ''])
  })

  test('the box can be deleted: the next Enter makes a plain item', async () => {
    const d = await open(MD)
    let now = enter(d, at(1, 5))
    opBackspace(d.ed, now)
    opBackspace(d.ed, at(2, 1))
    expect(lines(d)[2]).toBe('')
    opInsert(d.ed, at(2, 0), 'plain')
    now = enter(d, at(2, 5), 'next')
    await d.settled()
    expect(saveMarkdown(MD, d.st.blocks).text).toBe('- [ ] one\n- [x] two\n- plain\n- next\n')
  })
})
