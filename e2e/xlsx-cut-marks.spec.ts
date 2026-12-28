/** a cut marks its cells and changes nothing until it is pasted (#202) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { book, rows, unzip } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (props = {}, grid: Parameters<typeof rows>[0] = [[1, { f: 'A1*2', v: 2 }], [3]]) => {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(grid) }, { name: 'T', rows: rows([['t']]) }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'b.xlsx', editable: true, onSave: true, ...props })
}
const marks = (v: Viewer) => v.page.locator('.de-taken')
const press = (v: Viewer, k: string) => v.page.keyboard.press(k)
/** the marked cells: their border is one pixel to the left of and above the first, and ends with the last */
const marked = async (v: Viewer, from: string, to = from) => {
  await marks(v).waitFor()
  const m = (await marks(v).boundingBox())!
  const [a, b] = [await v.cellPoint(from), await v.cellPoint(to)]
  expect(m.x < a.x && m.x + m.width > b.x && m.y < a.y && m.y + m.height > b.y).toBe(true)
  return m
}

test('the cells stay, marked, and are saved; Escape lets them go; the paste moves them in one step', async () => {
  const v = await open()
  await v.clickCell('A1')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1')
  const xml = await (await unzip(new Blob([(await v.save()).bytes as Uint8Array<ArrayBuffer>]))).text('xl/worksheets/sheet1.xml')
  expect(xml).toMatch(/<c r="A1"[^>]*><v>1<\/v>/)
  expect([await v.shown('A1'), await v.shown('B1')]).toEqual(['1', '2'])
  await press(v, 'Escape')
  await marks(v).waitFor({ state: 'detached' })
  expect(await v.btn('Undo').isDisabled()).toBe(true)

  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1')
  await v.clickCell('C2')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('C2', '1')
  await v.waitShown('A1', '')
  await v.waitShown('B1', '2')
  await marks(v).waitFor({ state: 'detached' })
  expect(await v.formula('B1')).toBe('=C2*2')
  await press(v, 'ControlOrMeta+z')
  await v.waitShown('A1', '1')
  await v.waitShown('C2', '')
  expect(await v.btn('Undo').isDisabled()).toBe(true)
  expect(v.errors).toEqual([])
})

test('a copy is marked too, and stays so while it is pasted; another edit takes the mark away', async () => {
  const v = await open()
  await v.selectRange('A1', 'B2')
  await press(v, 'ControlOrMeta+c')
  await marked(v, 'A1', 'B2')
  for (const ref of ['D1', 'D4']) {
    await v.clickCell(ref)
    await press(v, 'ControlOrMeta+v')
    await v.waitShown(ref, '1')
  }
  await marked(v, 'A1', 'B2')
  await v.typeCell('F1', 'x')
  await marks(v).waitFor({ state: 'detached' })
  await v.clickCell('D7')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('D7', '1')
  expect(v.errors).toEqual([])
})

test('cut and pasted on another sheet; put where it was, it is let go and nothing is a step', async () => {
  const v = await open()
  await v.selectRange('A1', 'A2')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1', 'A2')
  await press(v, 'ControlOrMeta+v')
  await marks(v).waitFor({ state: 'detached' })
  expect([await v.shown('A1'), await v.btn('Undo').isDisabled()]).toEqual(['1', true])
  await press(v, 'ControlOrMeta+x')
  await marks(v).waitFor()
  const tab = (name: string) => v.page.locator('.de-tab[role=tab]', { hasText: name })
  await tab('T').click()
  await v.waitShown('A1', 't')
  expect(await marks(v).count()).toBe(0)
  await v.clickCell('B2')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('B3', '3')
  await tab('S').click()
  await v.waitShown('A1', '')
  await v.waitShown('B1', '2')
  expect(await v.formula('B1')).toBe('=T!B2*2')
  await press(v, 'ControlOrMeta+z')
  await tab('S').click()
  await v.waitShown('A2', '3')
  expect(v.errors).toEqual([])
})

test('cut, and pasted at once: the keys do not wait for the worker', async () => {
  const v = await open()
  await v.clickCell('A2')
  await press(v, 'ControlOrMeta+x')
  await marks(v).waitFor()
  await press(v, 'ArrowRight')
  await press(v, 'ControlOrMeta+v')
  // (the second is a copy of what the first moved)
  await press(v, 'ArrowRight')
  await press(v, 'ControlOrMeta+v')
  await v.page.keyboard.type('typed')
  await press(v, 'Enter')
  await v.waitShown('C2', 'typed')
  await v.waitShown('B2', '3')
  await v.waitShown('A2', '')
  expect(v.errors).toEqual([])
})

test('in a room: rows someone inserts take the mark along; what they type in the cells ends the cut', async () => {
  const PORT = 19_000 + Math.floor(Math.random() * 900)
  const server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  try {
    const http = `http://localhost:${PORT}/rooms/cut/file`
    for (let i = 0; i < 100 && !(await fetch(`http://localhost:${PORT}`).catch(() => null))?.ok; i++) await Bun.sleep(50)
    await fetch(http, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.xlsx`), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = (user: string) => viewer({ src: `${http}?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: 'cut', user, base: 0, editable: true })
    const [a, b] = [await join('Ann'), await join('Bo')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor()
    await a.typeCell('J10', 'one')
    await a.typeCell('J11', 'two')
    await b.waitShown('J11', 'two')
    await a.clickCell('J10')
    await press(a, 'ControlOrMeta+x')
    const was = await marked(a, 'J10')
    await b.clickCell('A9')
    await b.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await a.waitShown('J11', 'one')
    expect((await marked(a, 'J11')).y).toBeGreaterThan(was.y + 10)
    await a.clickCell('L3')
    await press(a, 'ControlOrMeta+v')
    for (const v of [a, b]) {
      await v.waitShown('L3', 'one')
      await v.waitShown('J11', '')
      await v.waitShown('J12', 'two')
    }
    await a.clickCell('J12')
    await press(a, 'ControlOrMeta+x')
    await marked(a, 'J12')
    await b.typeCell('J12', 'new')
    await a.waitShown('J12', 'new')
    await marks(a).waitFor({ state: 'detached' })
    await a.clickCell('L4')
    await press(a, 'ControlOrMeta+v')
    await b.waitShown('L4', 'two')
    expect([await a.shown('J12'), await b.shown('J12')]).toEqual(['new', 'new'])
  } finally {
    server.kill()
  }
}, 90_000)
