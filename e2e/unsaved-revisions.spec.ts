/**
 * "Unsaved" is a comparison of revisions, not a flag: what a save read, against what the document is now. A preview of
 * an edited source is the same document, and a save reads the source as it is (#426). With it: what is typed when a save
 * is asked for, or when editing is turned off; a name that comes after the file; where a drop lands.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { book, rows } from '../test/xlsx-builder'
import { fromB64, PNG, SAMPLES, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

declare global {
  interface Window {
    /** what `onSave` has stored, in order (base64) */
    __got: string[]
    /** calls of `onSave` that wait */
    __waiting: { ok: () => void; no: () => void }[]
    /** what became of each `save()`, by its order */
    __said: string[]
    __hold: boolean
  }
}

/** an `onSave` that stores what it gets, at once or (`__hold`) when let; `auto`: the host saves on every change */
const host = (v: Viewer, auto = false) =>
  v.page.evaluate((auto) => {
    window.__got = []
    window.__waiting = []
    window.__said = []
    window.__hold = false
    const b64 = async (blob: Blob) => {
      let s = ''
      for (const b of new Uint8Array(await blob.arrayBuffer())) s += String.fromCharCode(b)
      return btoa(s)
    }
    window.__setProps({
      onSave: async (blob: Blob) => {
        if (window.__hold) await new Promise<void>((ok, no) => window.__waiting.push({ ok, no: () => no(new Error('refused')) }))
        window.__got.push(await b64(blob))
      },
      onDirtyChange: (d: boolean) => {
        if (d && auto) window.__ctl.save().catch(() => {})
      },
    })
  }, auto)
const callSave = (v: Viewer) =>
  v.page.evaluate(() => {
    const i = window.__said.push('waiting') - 1
    window.__ctl.save().then(
      () => (window.__said[i] = 'stored'),
      (e: Error) => (window.__said[i] = e.message),
    )
  })
const settled = (v: Viewer) => v.page.waitForFunction(() => window.__said.every((s) => s !== 'waiting'), null, { timeout: 30_000 })
const dirty = (v: Viewer) => v.page.evaluate(() => window.__ctl.snapshot().dirty)
const asks = (v: Viewer) => v.page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })))
const got = (v: Viewer) => v.page.evaluate(() => window.__got)
const hold = (v: Viewer, on: boolean) => v.page.evaluate((on) => (window.__hold = on), on)
const letAll = (v: Viewer, ok = true) => v.page.evaluate((ok) => window.__waiting.splice(0).forEach((w) => (ok ? w.ok() : w.no())), ok)
const setProps = (v: Viewer, p: Record<string, unknown>) => v.page.evaluate((p) => window.__setProps(p), p)

const utf8 = (b64: string) => fromB64(b64).toString('utf8')
/** the pictures a saved Word document holds, as text */
async function pictures(b64: string) {
  const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(fromB64(b64))])))
  const names = [...(zip as unknown as { entries: Map<string, unknown> }).entries.keys()].filter((n) => n.endsWith('.svg'))
  return (await Promise.all(names.map((n) => zip.text(n)))).join('\n')
}

async function sourced(sample: string) {
  const v = await viewer({ src: `samples/${sample}`, editable: true, controller: true })
  await v.page.getByTestId('de-code-toggle').click()
  const input = v.page.getByTestId('de-source-input')
  await input.waitFor()
  return { v, input }
}
const chart = (label: string) => `flowchart TD\n  A[Start] --> B[${label}]\n`

describe('a preview of the source touches neither the edits nor what is stored', () => {
  for (const auto of [false, true]) {
    const by = auto ? 'an autosaving host' : 'save()'
    // two sizes: how long a preview takes is the machine's, and the letter has to fall while one is built
    for (const size of [800, 1500]) test(`Markdown, a slow preview (${size} paragraphs), a letter typed while it is built (${by})`, async () => {
      const { v, input } = await sourced('sample.md')
      await host(v, auto)
      const long = Array.from({ length: size }, (_, i) => `Paragraph ${i} with **some** words in it.`).join('\n\n')
      await input.fill(long)
      if (!auto) await callSave(v)
      // (past the preview's timer: it is being built, which takes a while for a text this long)
      // (in the page, on its own clock: the keys of the test are slow with a text this long)
      await input.evaluate(
        (el: HTMLTextAreaElement) =>
          new Promise<void>((done) =>
            setTimeout(() => {
              Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(el, el.value + 'Z')
              el.dispatchEvent(new Event('input', { bubbles: true }))
              done()
            }, 370),
          ),
      )
      // (the preview lands, then the one of the letter)
      await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Paragraph 0'), null, { timeout: 30_000 })
      await v.page.waitForTimeout(2500)
      if (!auto) await settled(v)
      const stored = utf8((await got(v)).at(-1)!)
      const isStored = stored.trimEnd().endsWith('.Z')
      expect(await dirty(v)).toBe(!isStored)
      expect(await asks(v)).toBe(!isStored)
      if (!auto) expect(isStored).toBe(false)
    }, 60_000)

    for (const after of [0, 360, 500]) {
      test(`a diagram saved ${after} ms after the source changed holds the new drawing (${by})`, async () => {
        const { v, input } = await sourced('flowchart.mmd')
        await host(v, auto)
        await input.fill(chart('Zebra'))
        if (!auto) {
          await v.page.waitForTimeout(after)
          await callSave(v)
          await settled(v)
          expect(await v.page.evaluate(() => window.__said)).toEqual(['stored'])
        } else await v.page.waitForFunction(() => window.__got.length > 0 && !window.__ctl.snapshot().dirty)
        expect(await pictures((await got(v)).at(-1)!)).toContain('Zebra')
        await v.page.waitForTimeout(900)
        expect(await dirty(v)).toBe(false)
        expect(await asks(v)).toBe(false)
      })
    }
  }

  test('the document shown is read-only while the source is ahead of it', async () => {
    const { v, input } = await sourced('sample.md')
    await input.fill(Array.from({ length: 800 }, (_, i) => `Line ${i}`).join('\n\n'))
    await v.page.getByTestId('de-code-toggle').click()
    expect(await v.page.locator('.de-pages[contenteditable=true]').count()).toBe(0)
    await v.page.locator('.de-pages[contenteditable=true]').waitFor()
    expect(await v.pagesText()).toContain('Line 0')
  })
})

/**
 * Edits, saves that succeed, fail or hang, and previews, in an order drawn from `seed`: whatever happened, the viewer
 * says "unsaved" exactly when what the host stored last differs from what a save would give now.
 */
async function storm(v: Viewer, seed: number, edit: (word: string, random: (n: number) => number) => Promise<void>, read: (b64: string) => Promise<string>) {
  const random = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  await host(v, seed % 3 === 0)
  await callSave(v)
  await settled(v)
  const log: string[] = []
  for (let i = 0; i < 24; i++) {
    const step = random(6)
    log.push(['edit', 'edit', 'save', 'hang', 'ok', 'fail'][step])
    if (step <= 1) await edit(`w${i}x`, random)
    else if (step === 2) await callSave(v)
    else if (step === 3) await hold(v, true)
    else {
      await hold(v, false)
      await letAll(v, step === 4)
    }
    await v.page.waitForTimeout([0, 0, 30, 360, 450][random(5)])
  }
  await hold(v, false)
  for (let i = 0; i < 20; i++) {
    await letAll(v)
    await v.page.waitForTimeout(300)
    if (await v.page.evaluate(() => window.__said.every((s) => s !== 'waiting') && !window.__waiting.length)) break
  }
  await v.page.waitForTimeout(800)
  const said = await dirty(v)
  const stored = await read((await got(v)).at(-1)!)
  const n = (await got(v)).length
  await callSave(v)
  await v.page.waitForFunction((n) => window.__got.length > n, n, { timeout: 30_000 })
  const now = await read((await got(v)).at(-1)!)
  expect({ seed, log, dirty: said }).toEqual({ seed, log, dirty: stored !== now })
}

describe('random edits, saves and previews', () => {
  for (const seed of [1, 2, 3, 4, 5, 6]) {
    test(`Markdown source and document, seed ${seed}`, async () => {
      const { v, input } = await sourced('sample.md')
      const toggle = v.page.getByTestId('de-code-toggle')
      await storm(
        v,
        seed * 7919,
        async (word, random) => {
          if (random(3)) {
            if (!(await input.count())) await toggle.click()
            await input.waitFor()
            await input.press('ControlOrMeta+End')
            await input.pressSequentially(` ${word}`)
          } else {
            if (await input.count()) await toggle.click()
            await v.page.locator('.de-pages[contenteditable=true]').waitFor()
            await v.page.locator('.de-pages [data-pa]').first().click()
            await v.page.keyboard.press('End')
            await v.page.keyboard.type(` ${word}`)
          }
        },
        async (b64) => utf8(b64),
      )
    }, 90_000)
  }
  for (const seed of [1, 2, 3]) {
    test(`a diagram's source, seed ${seed}`, async () => {
      const { v, input } = await sourced('flowchart.mmd')
      await storm(v, seed * 104729, (word) => input.fill(chart(word)), pictures)
    }, 90_000)
    test(`cells, seed ${seed}`, async () => {
      const v = await viewer({ src: 'samples/sample.xlsx', editable: true, controller: true })
      await storm(
        v,
        seed * 15485863,
        async (word, random) => {
          const ref = `J${1 + random(8)}`
          await v.typeCell(ref, word)
          await v.waitShown(ref, word)
        },
        async (b64) => {
          const sheet = await xlsxSheet(fromB64(b64))
          return Array.from({ length: 8 }, (_, i) => sheet.cell(`J${i + 1}`)).join()
        },
      )
    }, 90_000)
  }
})

const openCell = async (v: Viewer, ref: string, text: string) => {
  const p = await v.cellPoint(ref)
  await v.page.mouse.click(p.x, p.y)
  await v.page.keyboard.type(text)
}
const sheet = () => viewer({ src: 'samples/sample.xlsx', editable: true, controller: true })
const cellOf = async (b64: string, ref: string) => (await xlsxSheet(fromB64(b64))).cell(ref)

describe('what a save() waits for is decided when it is called', () => {
  test('a cell begun after the calls stays where it is typed', async () => {
    const v = await sheet()
    await host(v)
    await v.typeCell('A1', 'one')
    await hold(v, true)
    await callSave(v)
    await v.page.waitForFunction(() => window.__waiting.length === 1)
    await callSave(v)
    await openCell(v, 'A2', 'hal')
    await letAll(v)
    await settled(v)
    expect(await v.page.evaluate(() => window.__said)).toEqual(['stored', 'stored'])
    expect((await got(v)).length).toBe(1)
    expect(await v.page.locator('.de-cell-editor, .de-editor textarea, textarea').evaluateAll((all) => all.some((t) => (t as HTMLTextAreaElement).value === 'hal'))).toBe(true)
  })

  test('a cell being typed at the call is written and stored', async () => {
    const v = await sheet()
    await host(v)
    await v.typeCell('A1', 'one')
    await hold(v, true)
    await callSave(v)
    await v.page.waitForFunction(() => window.__waiting.length === 1)
    await openCell(v, 'A2', 'two')
    await callSave(v)
    await hold(v, false)
    await letAll(v)
    await settled(v)
    expect(await v.page.evaluate(() => window.__said)).toEqual(['stored', 'stored'])
    expect(await cellOf((await got(v)).at(-1)!, 'A2')).toBe('two')
  })
})

test('a host that saves each time it is told of unsaved changes hears of an edit made during a save', async () => {
  const v = await viewer({ src: 'samples/sample.xlsx', editable: true, controller: true })
  await v.typeCell('J1', 'zero')
  await host(v, true)
  await callSave(v)
  await settled(v)
  await hold(v, true)
  await v.typeCell('J2', 'one')
  await v.page.waitForFunction(() => window.__waiting.length === 1)
  await v.typeCell('J3', 'two')
  await v.waitShown('J3', 'two')
  await hold(v, false)
  await letAll(v)
  await v.page.waitForFunction(() => !window.__ctl.snapshot().dirty, null, { timeout: 20_000 })
  const last = (await got(v)).at(-1)!
  expect([await cellOf(last, 'J2'), await cellOf(last, 'J3')]).toEqual(['one', 'two'])
  // a save that fails is not told again: a host that saves when told would never stop
  await hold(v, true)
  await v.typeCell('J4', 'three')
  await v.page.waitForFunction(() => window.__waiting.length === 1)
  await v.typeCell('J5', 'four')
  await v.waitShown('J5', 'four')
  await letAll(v, false)
  await v.page.waitForTimeout(400)
  expect(await v.page.evaluate(() => window.__waiting.length)).toBe(0)
  expect(await dirty(v)).toBe(true)
})

describe('editing turned off: what was typed is in the document', () => {
  const off = async (v: Viewer) => {
    await setProps(v, { editable: false })
    await v.page.waitForTimeout(400)
  }

  test('a cell being typed is written', async () => {
    const v = await sheet()
    await host(v)
    await openCell(v, 'A1', 'typed')
    await off(v)
    await v.waitShown('A1', 'typed')
    expect(await dirty(v)).toBe(true)
    await callSave(v)
    await settled(v)
    expect(await cellOf((await got(v)).at(-1)!, 'A1')).toBe('typed')
  })

  test('a value the cell does not take is dropped, and said', async () => {
    const list = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" error="Pick Red or Blue." sqref="B2"><formula1>"Red,Blue"</formula1></dataValidation></dataValidations>`
    const file = await book({ sheets: [{ name: 'Data', rows: rows([['Item', 'Color'], ['Hat', null]]), tail: list }] })
    const v = await viewer({ src: `data:application/octet-stream;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'stock.xlsx', editable: true, controller: true })
    await openCell(v, 'B2', 'Purple')
    await off(v)
    await v.page.getByText('Pick Red or Blue.').waitFor()
    expect(await v.shown('B2')).toBe('')
    expect(await v.page.locator('textarea:focus').count()).toBe(0)
    expect(await dirty(v)).toBe(false)
    expect(await asks(v)).toBe(false)
  })

  test('a sheet name being typed is taken', async () => {
    const v = await sheet()
    await v.page.locator('.de-tab[role=tab]').first().dblclick()
    await v.page.locator('.de-tab-input').fill('Renamed')
    await off(v)
    expect(await v.page.locator('.de-tab[role=tab]').first().innerText()).toBe('Renamed')
    expect(v.errors).toEqual([])
  })

  test('a slide’s text being typed is written', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, controller: true })
    await host(v)
    await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').filter({ hasText: /\w/ }).first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type('Zebra')
    await off(v)
    await callSave(v)
    await settled(v)
    const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(fromB64((await got(v)).at(-1)!))])))
    expect(await zip.text('ppt/slides/slide1.xml')).toContain('Zebra')
  })

  test('the header being typed in its dialog is applied', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, controller: true })
    await v.btn('Header & footer').click()
    await v.page.locator('form[aria-label="Header and footer"] textarea').fill('Zebra header')
    await off(v)
    await v.page.waitForFunction(() => document.querySelector('.de-hf')?.textContent?.includes('Zebra header'))
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
    expect(await dirty(v)).toBe(true)
  })
})

describe('a name that comes after the file', () => {
  const script = () =>
    viewer({ src: 'gen/script', controller: true, editable: true }, { setup: (v) => v.page.route('**/gen/script', (r) => r.fulfill({ body: 'def main():\n    return 1\n' })) })

  test('with another extension, a file never edited is opened as it says', async () => {
    const v = await script()
    await setProps(v, { name: 'main.py' })
    await v.waitEvent('load', 2)
    await v.page.locator('[data-testid=de-code]').waitFor()
  })

  test('a name that says what it already is, or nothing, reads nothing again', async () => {
    const v = await script()
    for (const name of ['notes', 'notes.txt', 'report v1.2']) {
      await setProps(v, { name })
      await v.page.waitForTimeout(300)
      expect(await v.events('load')).toHaveLength(1)
    }
  })

  test('an edited one keeps what is in it', async () => {
    const v = await script()
    await v.page.locator('.de-pages [data-pa]').first().click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' # mine')
    await setProps(v, { name: 'main.py' })
    await v.page.waitForTimeout(600)
    expect(await v.events('load')).toHaveLength(1)
    expect(await v.pagesText()).toContain('# mine')
  })
})

describe('where a file is dropped', () => {
  const drop = (v: Viewer, selector: string, name: string, type: string, bytes: Buffer) =>
    v.page.evaluate(
      ([selector, name, type, b64]) => {
        const at = document.querySelector(selector)!.getBoundingClientRect()
        const data = new DataTransfer()
        data.items.add(new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], name, { type }))
        const x = at.left + at.width / 2
        const y = at.top + Math.min(at.height / 2, 100)
        const e = new DragEvent('drop', { bubbles: true, cancelable: true, composed: true, clientX: x, clientY: y, dataTransfer: data })
        document.querySelector(selector)!.dispatchEvent(e)
        return e.defaultPrevented
      },
      [selector, name, type, bytes.toString('base64')] as const,
    )
  const picture = (v: Viewer, selector: string) => drop(v, selector, 'dot.png', 'image/png', PNG)

  test('a picture: on the pages only, not on the toolbar nor under a dialog', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, controller: true })
    const images = () => v.page.locator('.de-pages img').count()
    const before = await images()
    for (const sel of ['.de-bar', '.de-ebar']) expect(await picture(v, sel)).toBe(true)
    // (an SVG too: it is a picture to a document being edited, never a file that takes its place from beside the pages)
    expect(await drop(v, '.de-bar', 'p.svg', 'image/svg+xml', Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>'))).toBe(true)
    await v.btn('Header & footer').click()
    await v.page.locator('.de-dialog').waitFor()
    for (const sel of ['.de-dialog', '.de-pages']) expect(await picture(v, sel)).toBe(true)
    await v.page.waitForTimeout(500)
    expect(await images()).toBe(before)
    expect(await dirty(v)).toBe(false)
  })

  test('a picture: not on the thumbnails or beside the slide', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, controller: true })
    for (const sel of ['.de-thumb', '.de-bar']) expect(await picture(v, sel)).toBe(true)
    await v.page.waitForTimeout(500)
    expect(await dirty(v)).toBe(false)
  })

  for (const [prop, props] of [
    ['toolbar={false}', { toolbar: false }],
    ['allowEdit={false}', { allowEdit: false }],
    ['headless', { headless: true }],
  ] as const) {
    test(`a file does not replace the document with ${prop}`, async () => {
      const v = await sheet()
      await setProps(v, props)
      await v.page.waitForTimeout(300)
      expect(await drop(v, '.de-grid', 'other.xlsx', '', readFileSync(`${SAMPLES}/sample.xlsx`))).toBe(true)
      await v.page.waitForTimeout(500)
      expect(await v.events('load')).toHaveLength(1)
    })
  }
})

