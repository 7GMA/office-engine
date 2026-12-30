import { describe, expect, test } from 'bun:test'
import type { Page } from 'playwright-core'
import { parasToDocx } from '../src/core/convert'
import { testFont } from '../test/font-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

async function moveIntoFrame(page: Page) {
  await page.waitForFunction(() => (document.getElementById('wc') as any).controller.snapshot().dirty)
  await page.evaluate(() => {
    const frame = document.createElement('iframe')
    frame.style.cssText = 'width:100%;height:500px'
    document.body.prepend(frame)
    frame.contentDocument!.body.append(document.getElementById('wc')!)
  })
  return page.frameLocator('iframe').locator('#wc')
}

async function editableFile(name?: string, body?: string) {
  const v = await viewer({}, { page: 'embed.html' })
  const wc = v.page.locator('#wc')
  await wc.locator('.de-page-inner').first().waitFor()
  if (name) await v.ctx.route('**/gen/' + name, (r) => r.fulfill({ body }))
  await wc.evaluate((el, name) => {
    el.setAttribute('save', 'host')
    el.setAttribute('editable', '')
    el.setAttribute('file-menu', 'true')
    if (name) el.setAttribute('src', 'gen/' + name)
    el.addEventListener('save', (e) => {
      e.preventDefault()
      ;(window as any).saved = (e as CustomEvent).detail
    })
  }, name)
  return { v, wc }
}

async function saveInFrame(page: Page) {
  await page.frameLocator('iframe').locator('#wc .de-bar button.de-mode', { hasText: 'Save' }).click()
  await page.waitForFunction(() => (window as any).saved)
  return page.evaluate(async () => {
    const { name, file } = (window as any).saved
    return { name, text: await file.text() }
  })
}

describe('embedding without React', () => {
  test('<office-viewer>: shadow DOM, attributes, load event', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    // rendered inside the element's shadow root, styles included there
    expect(await v.page.evaluate(() => !!document.getElementById('wc')!.shadowRoot?.querySelector('style#office-engine-styles'))).toBe(true)
    expect(await v.page.evaluate(() => (window as any).__wcEvents)).toEqual([{ kind: 'docx', name: 'sample.docx' }])
    // save="false" file-menu="false"
    expect(await wc.locator('.de-file').count()).toBe(0)
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    expect(await wc.locator('.de-bar button.de-mode', { hasText: /^(Save|Download)$/ }).count()).toBe(0)
    // attributes are live
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('toolbar', 'false'))
    await wc.locator('.de-bar').waitFor({ state: 'detached' })
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('src', 'samples/sample.pptx'))
    await wc.locator('.de-slide-inner').first().waitFor()
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('theme', 'dark'))
    await wc.locator('.de-root.de-dark').waitFor()
    // N3-010: one `load` per document (an attribute change is not a load)
    await v.page.waitForTimeout(300)
    expect(await v.page.evaluate(() => (window as any).__wcEvents)).toEqual([
      { kind: 'docx', name: 'sample.docx' },
      { kind: 'pptx', name: 'sample.pptx' },
    ])
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: file property', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    await v.page.evaluate(async () => {
      const wc = document.getElementById('wc') as HTMLElement & { file?: Blob }
      wc.file = await (await fetch('samples/sample.xlsx')).blob()
    })
    await v.page.locator('#wc .de-grid').waitFor()
  })

  test('<office-viewer>: file set before the element is defined (#427)', async () => {
    // the property lands on the element as the parser makes it, before the module that defines it runs
    const v = await viewer(
      {},
      {
        page: 'embed.html',
        setup: (v) =>
          v.ctx.addInitScript(() => {
            const seen = new MutationObserver(() => {
              const el = document.getElementById('wc') as (HTMLElement & { file?: Blob }) | null
              if (!el) return
              seen.disconnect()
              el.setAttribute('name', 'late.csv')
              el.file = new Blob(['late,value'])
            })
            seen.observe(document, { childList: true, subtree: true })
          }),
      },
    )
    await v.page.locator('#wc .de-grid').waitFor()
    expect(await v.page.evaluate(() => (window as any).__wcEvents)).toEqual([{ kind: 'xlsx', name: 'late.csv' }])
    // and the accessor works from then on
    await v.page.evaluate(async () => {
      const el = document.getElementById('wc') as HTMLElement & { file?: Blob }
      el.setAttribute('name', 'sample.docx')
      el.file = await (await fetch('samples/sample.docx')).blob()
    })
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: moving the element keeps the document, its edits and the scroll position (#427)', async () => {
    const paras = Array.from({ length: 300 }, (_, i) => ({ runs: [{ text: `Paragraph ${i + 1}` }] }))
    const docx = Buffer.from(await (await parasToDocx(paras)).arrayBuffer())
    const v = await viewer({}, { page: 'embed.html', setup: (v) => v.ctx.route('**/gen/long.docx', (r) => r.fulfill({ body: docx })) })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('src', 'gen/long.docx'))
    await wc.getByText('Paragraph 1', { exact: true }).waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    await wc.getByText('Paragraph 2', { exact: true }).click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' typed')
    await wc.getByText('Paragraph 2 typed', { exact: true }).waitFor()
    const scroller = wc.locator('.de-scroll')
    const top = () => scroller.evaluate((el) => el.scrollTop)
    await scroller.evaluate((el) => (el.scrollTop = 4000))
    await v.page.waitForTimeout(300)
    expect(await top()).toBe(4000)
    const loads = () => v.page.evaluate(() => (window as any).__wcEvents.length)
    const before = await loads()

    await v.page.evaluate(() => {
      const box = document.createElement('div')
      document.body.prepend(box)
      box.append(document.getElementById('wc')!)
    })
    await v.page.waitForTimeout(300)
    expect(await top()).toBe(4000)
    expect(await loads()).toBe(before)
    await scroller.evaluate((el) => (el.scrollTop = 0))
    await wc.getByText('Paragraph 2 typed', { exact: true }).waitFor()

    // an element taken out for good is torn down
    const left = await v.page.evaluate(async () => {
      const el = document.getElementById('wc')!
      el.remove()
      await new Promise((r) => setTimeout(r))
      return el.shadowRoot!.childNodes.length
    })
    expect(left).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: moved into another document, the viewer is mounted again there and keeps the open document (#427, #1194)', async () => {
    const paras = Array.from({ length: 50 }, (_, i) => ({ runs: [{ text: `Paragraph ${i + 1}` }] }))
    const docx = Buffer.from(await (await parasToDocx(paras)).arrayBuffer())
    const v = await viewer({}, { page: 'embed.html', setup: (v) => v.ctx.route('**/gen/move.docx', (r) => r.fulfill({ body: docx })) })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    await wc.evaluate((el) => {
      el.setAttribute('save', 'host')
      el.setAttribute('src', 'gen/move.docx')
    })
    await wc.getByText('Paragraph 1', { exact: true }).waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    await wc.getByText('Paragraph 2', { exact: true }).click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' typed')
    await wc.getByText('Paragraph 2 typed', { exact: true }).waitFor()
    const loads = () => v.page.evaluate(() => (window as any).__wcEvents.length)
    const before = await loads()

    const moved = await moveIntoFrame(v.page)
    await moved.locator('.de-page-inner').first().waitFor()
    // the view is made anew in the frame, the open document handed to it: one `load` for the new view, no re-open of the file
    await v.page.waitForFunction((n) => (window as any).__wcEvents.length === n + 1, before)
    // what was typed is still there, as when the element moves within its page
    await moved.getByText('Paragraph 2 typed', { exact: true }).waitFor()
    expect(await moved.evaluate((el) => ({
      dirty: (el as any).controller.snapshot().dirty,
      asks: !window.dispatchEvent(new Event('beforeunload', { cancelable: true })),
    }))).toEqual({ dirty: true, asks: true })
    expect(await v.page.evaluate(() => window.dispatchEvent(new Event('beforeunload', { cancelable: true })))).toBe(true)
    expect(v.errors).toEqual([])
  })

  for (const [name, body] of [['move.md', 'one\n\ntwo\n'], ['move.html', '<p>one</p><p>two</p>']]) {
    test('<office-viewer>: edits to ' + name + ' are saved after a move into a frame (#1194)', async () => {
      const { v, wc } = await editableFile(name, body)
      await wc.getByText('one', { exact: true }).click()
      await v.page.keyboard.press('End')
      await v.page.keyboard.type(' typed')
      await wc.getByText('one typed', { exact: true }).waitFor()
      const moved = await moveIntoFrame(v.page)
      await moved.getByText('one typed', { exact: true }).waitFor()
      expect(await saveInFrame(v.page)).toEqual({ name, text: body.replace('one', 'one typed') })
      await moved.locator('.de-save-dirty').waitFor({ state: 'detached' })
      expect(await moved.evaluate(() => window.dispatchEvent(new Event('beforeunload', { cancelable: true })))).toBe(true)
      expect(v.errors).toEqual([])
    })
  }

  test('<office-viewer>: a source file from File → Open keeps its edits in a frame (#1194)', async () => {
    const { v, wc } = await editableFile()
    await wc.evaluate((el) => el.setAttribute('name', 'original.docx'))
    await v.chooseFile(() => v.menu('Open…'), { name: 'move.ts', mimeType: 'text/plain', buffer: Buffer.from('const x = 1\r\n') })
    await wc.getByTestId('de-source-input').fill('const x = 2\n')
    const moved = await moveIntoFrame(v.page)
    const shown = await moved.getByTestId('de-source-input').inputValue()
    expect({ shown, saved: await saveInFrame(v.page) }).toEqual({ shown: 'const x = 2\n', saved: { name: 'move.ts', text: 'const x = 2\r\n' } })
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: a save the host accepts after the move clears the warning in the frame (#1194)', async () => {
    const { v, wc } = await editableFile('move.ts', 'const x = 1\n')
    await wc.getByTestId('de-source-input').fill('const x = 2\n')
    await wc.evaluate((el) => el.addEventListener('save', (e) => {
      ;(e as CustomEvent).detail.waitUntil(new Promise((resolve) => ((window as any).stored = resolve)))
    }))
    await wc.locator('.de-save-dirty').click()
    await v.page.waitForFunction(() => (window as any).stored)
    const moved = await moveIntoFrame(v.page)
    await moved.locator('.de-save-dirty').waitFor()
    await v.page.evaluate(() => (window as any).stored())
    await moved.locator('.de-save-dirty, .de-mode[aria-disabled=true]').waitFor({ state: 'detached' })
    expect(await moved.evaluate((el) => (el as any).controller.snapshot().saving)).toBe(false)
    expect(await moved.evaluate(() => window.dispatchEvent(new Event('beforeunload', { cancelable: true })))).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: fonts attribute (URLs), fonts property (bytes too)', async () => {
    const font = Buffer.from(testFont({ family: 'Wide Test' }))
    const docx = Buffer.from(await (await parasToDocx([{ runs: [{ text: 'Wide', set: { font: 'Wide Test' } }] }])).arrayBuffer())
    const asked: string[] = []
    const v = await viewer(
      {},
      {
        page: 'embed.html',
        setup: (v) =>
          v.ctx.route('**/gen/**', (r) => {
            const name = new URL(r.request().url()).pathname.split('/').pop()!
            asked.push(name)
            return r.fulfill({ body: name.endsWith('.docx') ? docx : font })
          }),
      },
    )
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    const faces = () => v.page.evaluate(() => [...document.fonts].map((f) => `${f.family.replace(/"/g, '')} ${f.status}`))
    await v.page.evaluate(() => {
      const el = document.getElementById('wc')!
      el.setAttribute('fonts', JSON.stringify([{ family: 'Wide Test', src: '/gen/wide.ttf' }]))
      el.setAttribute('src', 'gen/wide.docx')
    })
    await v.page.waitForFunction(() => [...document.fonts].some((f) => f.status === 'loaded'))
    expect(asked).toEqual(['wide.docx', 'wide.ttf'])
    expect(await faces()).toEqual(['Wide Test loaded'])
    // the property wins over the attribute: the bytes, and the file at the URL is let go
    await v.page.evaluate((bytes) => {
      const el = document.getElementById('wc') as HTMLElement & { fonts?: unknown }
      el.fonts = [{ family: 'Wide Test', src: new Uint8Array(bytes).buffer, weight: 700 }]
    }, [...font])
    await v.page.waitForFunction(() => [...document.fonts].length === 1 && [...document.fonts][0].weight === '700')
    expect(await faces()).toEqual(['Wide Test loaded'])
    expect(asked).toEqual(['wide.docx', 'wide.ttf'])
    expect(v.errors).toEqual([])
  })

  test('mount(): options, update(), destroy()', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const host = v.page.locator('#mounted')
    await host.locator('.de-grid').waitFor()
    expect(await host.locator('.de-bar').count()).toBe(0)
    await v.page.evaluate(() => (window as any).__mounted.update({ toolbar: true }))
    await host.locator('.de-bar').waitFor()
    expect(await host.locator('.de-title').innerText()).toBe('sample.xlsx')
    await v.page.evaluate(() => (window as any).__mounted.destroy())
    expect(await host.innerHTML()).toBe('')
  })

  test('locale and strings update live through mount() and the web component', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    const host = v.page.locator('#mounted')
    await wc.locator('.de-page-inner').first().waitFor()
    await host.locator('.de-grid').waitFor()
    await v.page.evaluate(() => {
      const el = document.getElementById('wc') as HTMLElement & { strings?: { file?: { menu?: string } } }
      el.setAttribute('file-menu', 'true')
      const de = window.__german
      el.strings = { ...de, file: { ...de.file, menu: 'Ablage' } }
      ;(window as any).__mounted.update({ toolbar: true, strings: { ...de, file: { ...de.file, menu: 'Dateien' } } })
    })
    await wc.getByRole('button', { name: 'Ablage', exact: true }).waitFor()
    await host.getByRole('button', { name: 'Dateien', exact: true }).waitFor()
    await wc.getByRole('button', { name: 'Ablage', exact: true }).click()
    expect(await wc.locator('.de-dd-pop').innerText()).toContain('Öffnen…')
    await v.page.keyboard.press('Escape')
    await v.page.evaluate(() => {
      const el = document.getElementById('wc') as HTMLElement & { strings?: object }
      el.strings = undefined
      el.setAttribute('locale', 'fr-FR')
      ;(window as any).__mounted.update({ locale: 'en', strings: undefined })
    })
    await wc.getByRole('button', { name: 'File', exact: true }).waitFor()
    await host.getByRole('button', { name: 'File', exact: true }).waitFor()
    expect((await v.page.evaluate(() => (window as any).__wcEvents)).length).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer locale>: numbers typed are read in it; the attribute is live (#17)', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    await v.page.evaluate(() => {
      const el = document.getElementById('wc')!
      el.setAttribute('locale', 'de-DE')
      el.setAttribute('src', 'samples/sample.xlsx')
    })
    await wc.locator('.de-grid').waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    const size = wc.locator('input[aria-label="Font size"]')
    const typeSize = async (text: string) => {
      await size.click()
      await size.fill(text)
      await size.press('Enter')
      await v.page.waitForTimeout(300)
    }
    await typeSize('12,5')
    expect(await size.inputValue()).toBe('12,5')
    await v.page.evaluate(() => document.getElementById('wc')!.removeAttribute('locale'))
    await v.page.waitForFunction(() => (document.getElementById('wc')!.shadowRoot!.querySelector('input[aria-label="Font size"]') as HTMLInputElement).value === '12.5')
    await typeSize('1,234')
    expect(await size.inputValue()).toBe('12.5')
    await typeSize('10,5')
    expect(await size.inputValue()).toBe('10.5')
    expect(v.errors).toEqual([])
  })
})
