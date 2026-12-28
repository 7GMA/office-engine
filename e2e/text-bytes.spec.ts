/** A text file that is edited and saved comes back as it came: encoding, byte order mark, line breaks, declaration. */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { fromB64, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const latin = (s: string) => Buffer.from(s, 'latin1')
const utf8 = (s: string) => Buffer.from(s, 'utf8')
const bytes = (...parts: (string | number[] | Buffer)[]) => Buffer.concat(parts.map((p) => (typeof p === 'string' ? latin(p) : Buffer.from(p))))
const hex = (b: Buffer) => b.toString('hex')

/** opens `file` as a file named `name`, in place of the document shown */
async function open(v: Viewer, file: Buffer, name: string) {
  await v.page.evaluate(([b, n]) => window.__setProps({ src: new Blob([new Uint8Array(b as number[])]), name: n as string }), [[...file], name] as const)
  await v.page.waitForFunction((n) => document.querySelector('.de-bar .de-title')?.textContent === n, name)
}

const start = () => viewer({ src: 'samples/sample.docx', onSave: true, editable: true })

async function fileSave(v: Viewer): Promise<Buffer> {
  const n = (await v.events('save')).length
  await v.menu('Save')
  return fromB64((await v.waitEvent('save', n + 1)).b64 as string)
}

/** types `text` at the start of the source */
async function typeFirst(v: Viewer, text: string) {
  const input = v.page.getByTestId('de-source-input')
  await input.evaluate((el: HTMLTextAreaElement) => {
    el.focus()
    el.setSelectionRange(0, 0)
  })
  await v.page.keyboard.type(text)
}

const source = async (v: Viewer) => {
  await v.page.getByTestId('de-code-toggle').click()
  await v.page.getByTestId('de-source-input').waitFor()
}

describe('a source file', () => {
  const cases: [string, Buffer, Buffer][] = [
    ['UTF-8 with a byte order mark, CRLF', bytes([0xef, 0xbb, 0xbf], 'x=1\r\ny=2\r\n'), bytes([0xef, 0xbb, 0xbf], '#x=1\r\ny=2\r\n')],
    ['UTF-16LE with a byte order mark', bytes([0xff, 0xfe], Buffer.from('x=1\n', 'utf16le')), bytes([0xff, 0xfe], Buffer.from('#x=1\n', 'utf16le'))],
    ['Windows-1252', bytes('name = caf', [0xe9], '\n'), bytes('#name = caf', [0xe9], '\n')],
    ['mixed line ends', latin('a\r\nb\nc\r\n'), latin('#a\r\nb\nc\r\n')],
    ['CR line ends', latin('a\rb\r'), latin('#a\rb\r')],
  ]
  test.each(cases)('%s: saved as it was but for what was typed', async (_, file, want) => {
    const v = await start()
    await open(v, file, 'script.py')
    await v.page.getByTestId('de-source-input').waitFor()
    expect(hex(await fileSave(v))).toBe(hex(file))
    await typeFirst(v, '#')
    expect(hex((await v.save()).bytes)).toBe(hex(want))
    expect(v.errors).toEqual([])
  })

  test('keeps the type it came with', async () => {
    const v = await start()
    await v.page.evaluate(() => window.__setProps({ src: new Blob(['{"a":1}\n'], { type: 'application/json' }), name: 'a.json' }))
    const input = v.page.getByTestId('de-source-input')
    await input.waitFor()
    const type = async () => {
      const n = (await v.events('save')).length
      await v.menu('Save')
      return (await v.waitEvent('save', n + 1)).mime
    }
    expect(await type()).toBe('application/json;charset=utf-8')
    await input.fill('{"a":2}\n')
    expect(await type()).toBe('application/json;charset=utf-8')
  })

  test('a character the encoding cannot hold: saved as UTF-8 and said; the next save without it is as before', async () => {
    const v = await start()
    const file = bytes('name = caf', [0xe9], '\r\n')
    await open(v, file, 'script.py')
    const input = v.page.getByTestId('de-source-input')
    await input.waitFor()
    await input.fill('name = café\nmoney = ✓\n')
    expect(hex((await v.save()).bytes)).toBe(hex(utf8('name = café\r\nmoney = ✓\r\n')))
    expect(await v.toast()).toContain('UTF-8')
    expect(await v.toast()).toContain('windows-1252')
    await input.fill('name = café\n')
    expect(hex((await v.save()).bytes)).toBe(hex(file))
    expect(v.errors).toEqual([])
  })
})

test('the message comes with the save that went through', async () => {
  const v = await start()
  await open(v, bytes('name = caf', [0xe9], '\n'), 'script.py')
  const input = v.page.getByTestId('de-source-input')
  await input.waitFor()
  await v.page.evaluate(() => window.__setProps({ onSave: () => Promise.reject(new Error('disk full')) }))
  await input.fill('money = ✓\n')
  await v.menu('Save')
  await v.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('disk full'))
  await v.page.evaluate(() => window.__setProps({ onSave: () => Promise.resolve() }))
  await v.menu('Save')
  await v.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('windows-1252'))
}, 60_000)

describe('a web page', () => {
  const page = (charset: string, body: number[]) => bytes(`<!doctype html>\n<meta charset="${charset}">\n<p>`, body, '</p>\n')

  test('is read in the character set it declares', async () => {
    const v = await start()
    const cases: [Buffer, string][] = [
      [page('windows-1251', [0xcf, 0xf0, 0xe8, 0xe2, 0xe5, 0xf2]), 'Привет'],
      [bytes('<meta http-equiv="Content-Type" content="text/html; charset=Shift_JIS">\n<p>', [0x93, 0xfa, 0x96, 0x7b], '</p>\n'), '日本'],
      [page('iso-8859-2', [0x5a, 0x61, 0xbf, 0xf3, 0xb3, 0xe6]), 'Zażółć'],
    ]
    for (const [k, [file, word]] of cases.entries()) {
      await open(v, file, `p${k}.html`)
      await v.page.waitForFunction((w) => document.querySelector('.de-pages')?.textContent?.includes(w), word)
      expect(hex(await fileSave(v))).toBe(hex(file))
    }
    expect(v.errors).toEqual([])
  })

  test('edited as a document: the paragraphs not edited keep their bytes, the declaration stays true', async () => {
    const v = await start()
    const head = '<!doctype html>\r\n<html><head><meta charset="windows-1252"></head>\r\n<body>\r\n'
    const file = bytes(head, '<p>Caf', [0xe9], ' untouched</p>\r\n<p>Edit me</p>\r\n</body></html>\r\n')
    await open(v, file, 'page.html')
    await v.edit()
    await v.selectText('Edit me', 'end')
    await v.page.keyboard.type(' too')
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('me too'))
    const saved = (await v.save()).bytes
    expect(saved.toString('latin1')).toStartWith(latin(head + '<p>Caf').toString('latin1') + '\xe9 untouched</p>\r\n')
    expect(saved.toString('latin1')).toContain('Edit me too')
    expect(saved.toString('latin1').replace(/\r\n/g, '')).not.toContain('\n')
    // one that does not fit: the whole page as UTF-8, and it says so
    await v.selectText('me too', 'end')
    await v.page.keyboard.type(' ✓')
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('✓'))
    const wide = (await v.save()).bytes.toString('utf8')
    expect(wide).toContain('<meta charset="utf-8">')
    expect(wide).toContain('<p>Café untouched</p>\r\n')
    expect(await v.toast()).toContain('windows-1252')
    expect(v.errors).toEqual([])
  })

  test('edited as source: the preview reads it right, an edited declaration is followed, the download is the same', async () => {
    const v = await start()
    const file = page('windows-1251', [0xcf, 0xf0])
    await open(v, file, 'page.html')
    await source(v)
    const input = v.page.getByTestId('de-source-input')
    await input.fill((await input.inputValue()).replace('Пр', 'Пример'))
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Пример'))
    const want = page('windows-1251', [0xcf, 0xf0, 0xe8, 0xec, 0xe5, 0xf0])
    expect(hex((await v.save()).bytes)).toBe(hex(want))
    const download = await v.download(() => v.page.getByTitle('Download the source').click())
    expect(hex(download.bytes)).toBe(hex(want))
    await input.fill((await input.inputValue()).replace('windows-1251', 'koi8-r'))
    expect(hex((await v.save()).bytes)).toBe(hex(page('koi8-r', [0xf0, 0xd2, 0xc9, 0xcd, 0xc5, 0xd2])))
    expect(v.errors).toEqual([])
  })
})

test('a Markdown file in Windows-1252 with mixed line ends: one edited line, every other byte as it was', async () => {
  const v = await start()
  const file = bytes('# Caf', [0xe9], '\r\n\nfirst line\n\r\nlast ', [0x80], ' line')
  await open(v, file, 'notes.md')
  expect(hex(await fileSave(v))).toBe(hex(file))
  await v.edit()
  await v.selectText('first line', 'end')
  await v.page.keyboard.type('!')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('line!'))
  expect(hex((await v.save()).bytes)).toBe(hex(bytes('# Caf', [0xe9], '\r\n\nfirst line!\n\r\nlast ', [0x80], ' line')))
  expect(v.errors).toEqual([])
})

test('an SVG file: its source saved and the picture downloaded in its own encoding', async () => {
  const v = await start()
  const svg = (word: number[]) => bytes('<?xml version="1.0" encoding="iso-8859-5"?>\r\n<svg xmlns="http://www.w3.org/2000/svg" width="90" height="30">\r\n<text x="1" y="20">', word, '</text>\r\n</svg>\r\n')
  await open(v, svg([0xbf]), 'a.svg')
  await v.page.getByTestId('de-picture').waitFor()
  await source(v)
  const input = v.page.getByTestId('de-source-input')
  await input.fill((await input.inputValue()).replace('П', 'ПП'))
  expect(hex((await v.save()).bytes)).toBe(hex(svg([0xbf, 0xbf])))
  expect(hex((await v.downloadAs('SVG picture')).bytes)).toBe(hex(svg([0xbf, 0xbf])))
  expect(v.errors).toEqual([])
})

describe('in a room', () => {
  const PORT = 19_000 + Math.floor(Math.random() * 1000)
  const HTTP = `http://localhost:${PORT}`
  let server: ReturnType<typeof Bun.spawn> | null = null
  beforeAll(async () => {
    server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT), SNAPSHOT_EVERY: '2' }, stdout: 'ignore', stderr: 'inherit' })
    for (let i = 0; i < 100; i++) {
      try {
        if ((await fetch(HTTP)).ok) return
      } catch {
        // not listening yet
      }
      await Bun.sleep(50)
    }
    throw new Error('collab server did not start')
  })
  afterAll(() => server?.kill())

  const files: [string, Buffer, Buffer][] = [
    ['a.md', bytes('# Caf', [0xe9], '\r\n\nText end\n'), bytes('# Caf', [0xe9], '\r\n\nText end TYPED\n')],
    [
      'a.html',
      bytes('<meta charset=windows-1252>\r\n<p>Caf', [0xe9], '</p>\n<p>Text end</p>'),
      bytes('<meta charset=windows-1252>\r\n<p>Caf', [0xe9], '</p>\n<p>Text end TYPED</p>'),
    ],
  ]
  test.each(files)('%s: every copy, also one that joins later, saves the same bytes', async (name, file, want) => {
    const id = 'e2e-text' + Math.random().toString(36).slice(2, 8)
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: new Uint8Array(file), headers: { 'X-File-Name': name } })
    const join = async (user: string) => {
      // (as a client that joins is told: the file to open, and the snapshot it holds)
      const head = await fetch(`${HTTP}/rooms/${id}`).then((r) => r.json() as Promise<{ snapshot: number }>)
      const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=${head.snapshot}`, name, collab: `ws://localhost:${PORT}/collab`, room: id, user, base: head.snapshot, editable: true, controller: true, onSave: true })
      await v.page.locator('.de-collab-live').waitFor({ timeout: 10_000 })
      return v
    }
    const shows = (v: Viewer) => v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('TYPED'))
    const saved = async (v: Viewer) => {
      const n = (await v.events('save')).length
      await v.page.evaluate(() => window.__ctl.save())
      return hex(fromB64((await v.waitEvent('save', n + 1)).b64 as string))
    }
    const a = await join('Ann')
    const b = await join('Bob')
    await a.selectText('Text end', 'end')
    await a.page.keyboard.type(' TYPED')
    await shows(b)
    expect(await saved(a)).toBe(hex(want))
    expect(await saved(b)).toBe(hex(want))
    const c = await join('Cat')
    await shows(c)
    expect(await saved(c)).toBe(hex(want))
  }, 90_000)
})
