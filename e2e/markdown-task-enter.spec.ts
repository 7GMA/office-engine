/** Enter in a task list of a Markdown file: the next item has its box, in the view and in the saved file (#842). */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const MD = '- [ ] one\n- [x] two\n'
const open = (md: string) =>
  viewer({ src: 'gen/tasks.md', name: 'tasks.md', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/tasks.md', (r) => r.fulfill({ body: md, contentType: 'text/markdown' })) })
type V = Awaited<ReturnType<typeof open>>
const saved = async (v: V) => (await v.save()).bytes.toString()
const shows = (v: V, want: string[]) => v.page.waitForFunction((w) => [...document.querySelectorAll('.de-pages [data-pa]')].map((p) => p.textContent!.replace(/[\u200b\u00a0]/g, ' ').replace(/^[•\t ]+/, '').trimEnd()).join('|') === w, want.join('|'))

test('typed after Enter, then Enter twice: a third task, and a paragraph after the list', async () => {
  const v = await open(MD)
  await v.selectText('two', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('three')
  await shows(v, ['☐ one', '☑ two', '☐ three'])
  expect(await saved(v)).toBe(`${MD}- [ ] three\n`)
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('after')
  await shows(v, ['☐ one', '☑ two', '☐ three', 'after'])
  // (set in as the list was, as after a plain one: the file says that it belongs to the last item)
  expect(await saved(v)).toBe(`${MD}- [ ] three\n\n  after\n`)
  expect(v.errors).toEqual([])
})

test('undone with the keyboard', async () => {
  const v = await open(MD)
  await v.selectText('one', 'end')
  await v.page.keyboard.press('Enter')
  await shows(v, ['☐ one', '☐', '☑ two'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await shows(v, ['☐ one', '☑ two'])
})
