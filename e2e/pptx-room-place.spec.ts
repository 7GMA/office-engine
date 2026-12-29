/** In a room, what others do to other shapes and slides leaves a person where they are, and shows where the others are (#433) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 18_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

async function pair(file = 'sample.pptx') {
  const id = `p${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/${file}`), headers: { 'X-File-Name': file } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: file, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const goTo = async (v: Viewer, slide: number) => {
  await v.page.locator('.de-thumb').nth(slide - 1).click()
  await v.page.waitForFunction((n) => document.querySelector('.de-thumb[aria-current="true"] .de-thumb-n')?.textContent === String(n), slide)
}
const command = async (v: Viewer, slide: number, name: string) => {
  await v.page.locator('.de-thumb').nth(slide - 1).click({ button: 'right' })
  await v.page.getByRole('menuitem', { name }).click()
}
const shape = (v: Viewer, text: string) => v.page.locator('.de-slide-frame[data-slide="3"] [data-sid]', { hasText: text }).first()
/** the slide looked at: its number in the list, what it says, and how far it is from the top of the view */
const place = (v: Viewer) =>
  v.page.evaluate(() => {
    const n = document.querySelector('.de-thumb[aria-current="true"] .de-thumb-n')?.textContent
    const el = document.querySelector(`.de-slide-frame[data-slide="${n}"]`)
    return { n, text: el?.textContent?.slice(0, 24), top: el?.getBoundingClientRect().top ?? 0 }
  })
const until = async (what: () => Promise<unknown>, want: unknown) => {
  for (let i = 0; i < 80 && JSON.stringify(await what()) !== JSON.stringify(want); i++) await Bun.sleep(100)
  expect(await what()).toEqual(want)
}
/** `v` looks at the slide `was` is of, which is number `n` now, at the same place (a scroll position is rounded) */
const stays = async (v: Viewer, was: Awaited<ReturnType<typeof place>>, n: string) => {
  const seen = async () => {
    const p = await place(v)
    return [p.n, p.text, Math.abs(p.top - was.top) < 3]
  }
  await until(seen, [n, was.text, true])
}

test('another shape deleted: the text box being typed in keeps the keyboard', async () => {
  const [ann, bob] = await pair()
  for (const v of [ann, bob]) await goTo(v, 3)
  await shape(bob, 'Oval').locator('.de-txt').click()
  await bob.page.locator('.de-txt-edit').waitFor()
  await bob.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  await bob.page.keyboard.type(' ONE')
  await shape(ann, 'Oval ONE').waitFor()
  await shape(ann, 'Rounded').locator('.de-txt').click()
  await ann.page.locator('.de-txt-edit').waitFor()
  await ann.page.keyboard.press('Escape')
  await ann.page.keyboard.press('Delete')
  await shape(bob, 'Rounded').waitFor({ state: 'detached' })
  await bob.page.keyboard.type(' TWO')
  for (const v of [ann, bob]) {
    await shape(v, 'Oval ONE TWO').waitFor()
    expect(v.errors).toEqual([])
  }
})

test('slides deleted, added and moved before the one looked at: it stays in view, at its place', async () => {
  const [ann, bob] = await pair()
  await goTo(bob, 3)
  const was = await place(bob)
  await command(ann, 1, 'Delete slide')
  await stays(bob, was, '2')
  await command(ann, 1, 'New slide')
  await stays(bob, was, '3')
  // one from after it to before it, and it itself
  await command(ann, 4, 'Move slide up')
  await stays(bob, was, '4')
  await command(ann, 4, 'Move slide up')
  await stays(bob, was, '3')
  // (the one looked at is deleted itself: the next one takes its place)
  await command(ann, 3, 'Delete slide')
  await bob.page.waitForFunction(() => document.querySelector('.de-status')?.textContent?.endsWith('of 4'))
  await until(async () => (await place(bob)).n, '3')
  expect(bob.errors).toEqual([])
})

test('two slides deleted before it at once, while the page is busy: the slide looked at stays in view', async () => {
  const [ann, bob] = await pair()
  await goTo(bob, 4)
  const was = await place(bob)
  const busy = bob.page.evaluate(() => {
    const end = performance.now() + 4000
    while (performance.now() < end);
  })
  for (const left of [4, 3]) {
    await command(ann, 1, 'Delete slide')
    await ann.page.waitForFunction((n) => document.querySelector('.de-status')?.textContent?.endsWith(`of ${n}`), left)
  }
  await busy
  await stays(bob, was, '2')
  expect(bob.errors).toEqual([])
})

test('the slide, and the sheet, another is on has a mark in the list', async () => {
  const [ann, bob] = await pair()
  const marked = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-thumb')].flatMap((t) => (t.querySelector('.de-peers-at') ? [[t.querySelector('.de-thumb-n')!.textContent, t.querySelector<HTMLElement>('.de-peers-at')!.title]] : [])))
  await goTo(bob, 3)
  await until(() => marked(ann), [['3', 'Bob']])
  await goTo(bob, 2)
  await until(() => marked(ann), [['2', 'Bob']])
  await until(() => marked(bob), [['1', 'Ann']])

  const [cat, dan] = await pair('sample.xlsx')
  const tabs = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-tab')].flatMap((t, i) => (t.querySelector('.de-peers-at') ? [i] : [])))
  const at = await tabs(cat)
  await dan.page.getByRole('tab').nth(1).click()
  await until(async () => (await tabs(cat)).length, 1)
  expect(await tabs(cat)).not.toEqual(at)
  for (const v of [ann, bob, cat, dan]) expect(v.errors).toEqual([])
})
