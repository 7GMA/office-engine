import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { docxParas, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const MD =
  '# Notes\n\n```javascript\nconst greeting = "Hello";\nconsole.log(greeting);\n```\n\n```cobol\nMOVE A TO B.\n```\n\n```mermaid\nflowchart LR\n  A --> B\n```\n\nEnd.\n'

/** opens `text` as a file named `name` (a Blob, as a host passes one) */
async function openText(v: Viewer, text: string, name: string, extra: Record<string, unknown> = {}) {
  await v.page.evaluate(([t, n, x]) => window.__setProps({ src: new Blob([t as string]), name: n as string, ...(x as object) }), [text, name, extra] as const)
  await v.page.waitForFunction((n) => document.querySelector('.de-bar .de-title')?.textContent === n, name)
}

/** WCAG contrast of two CSS rgb() colors */
function contrast(a: string, b: string): number {
  const lum = (c: string) => {
    const [r, g, bl] = (c.match(/\d+(\.\d+)?/g) ?? []).slice(0, 3).map((x) => {
      const v = Number(x) / 255
      return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4
    })
    return 0.2126 * r + 0.7152 * g + 0.0722 * bl
  }
  const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p)
  return (x + 0.05) / (y + 0.05)
}

/** the color of each token class shown in `scope`, with the background behind it */
async function tokenColors(v: Viewer, scope: string, bg: string) {
  return v.page.evaluate(
    ([s, b]) => {
      const out: Record<string, [string, string]> = {}
      const back = getComputedStyle(document.querySelector(b)!).backgroundColor
      for (const el of document.querySelectorAll<HTMLElement>(`${s} [class^="de-tk-"]`)) out[el.className] ??= [getComputedStyle(el).color, back]
      return out
    },
    [scope, bg] as const,
  )
}

describe('syntax highlighting', () => {
  test('a Markdown code block is colored by its language; opening it changes nothing', async () => {
    // (the dark theme: the page stays paper, its code keeps colors readable on it)
    const v = await viewer({ src: 'samples/sample.docx', onSave: true, theme: 'dark' })
    const { page } = v
    await openText(v, MD, 'notes.md')
    const block = page.locator('.de-page-inner .de-p.de-code[data-code="javascript"]')
    await block.waitFor()
    expect(await block.locator('.de-tk-k', { hasText: 'const' }).count()).toBe(1)
    expect(await block.locator('.de-tk-s').first().innerText()).toBe('"Hello"')
    expect(await block.locator('.de-tk-f', { hasText: 'log' }).count()).toBe(1)
    // the text is the code, as it is
    expect(await block.innerText()).toBe('const greeting = "Hello";\nconsole.log(greeting);')
    // a language the viewer does not know: plain code; the diagram is drawn
    const cobol = page.locator('.de-page-inner .de-p.de-code[data-code="cobol"]')
    expect(await cobol.innerText()).toBe('MOVE A TO B.')
    expect(await cobol.locator('[class^="de-tk-"]').count()).toBe(0)
    expect(await page.locator('.de-page-inner img').count()).toBe(1)
    expect(await page.locator('.de-pages').innerText()).not.toContain('flowchart')
    // paper colors on the page: readable on white in the dark theme too
    const colors = await tokenColors(v, '.de-p.de-code', '.de-page')
    expect(Object.keys(colors).sort()).toEqual(['de-tk-f', 'de-tk-k', 'de-tk-s'])
    for (const [fg, bg] of Object.values(colors)) expect(contrast(fg, bg)).toBeGreaterThan(4.5)
    // not changed by being shown: no unsaved changes, nothing to undo
    await v.edit()
    await v.selectText('greeting', 'end')
    await page.keyboard.press('ControlOrMeta+z')
    await page.waitForTimeout(300)
    expect(await block.innerText()).toBe('const greeting = "Hello";\nconsole.log(greeting);')
    expect((await v.events('dirty')).filter((e) => e.dirty)).toEqual([])
    expect(await page.locator('.de-save-dirty').count()).toBe(0)
    // File → Save: the file as it was
    const n = (await v.events('save')).length
    await v.menu('Save')
    const saved = await v.waitEvent('save', n + 1)
    expect(Buffer.from(saved.b64 as string, 'base64').toString('utf8')).toBe(MD)
    // the source beside the document: the block colored in its language there too
    await page.getByTestId('de-code-toggle').click()
    const hl = page.locator('[data-testid=de-source] .de-src-hl')
    await hl.waitFor()
    expect(await hl.locator('.de-tk-k', { hasText: 'const' }).count()).toBe(1)
    expect(await hl.locator('.de-tk-s', { hasText: '"Hello"' }).count()).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('editing inside a code block: the colors follow, Enter is a new line of code, saved as the right Markdown', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true })
    const { page } = v
    await openText(v, MD, 'notes.md')
    await page.locator('.de-p.de-code[data-code="javascript"] .de-tk-s').waitFor()
    await v.edit()
    await v.selectText('"Hello"', 'end')
    await page.keyboard.type(' + "!"')
    await page.keyboard.press('End')
    await page.keyboard.press('Enter')
    await page.keyboard.type('done()')
    const block = page.locator('.de-p.de-code[data-code="javascript"]')
    await page.waitForFunction(() => document.querySelector('.de-p.de-code[data-code="javascript"]')?.textContent?.includes('done()'))
    // still one block, colored as typed
    expect(await page.locator('.de-pages .de-p.de-code').count()).toBe(2)
    expect(await block.locator('.de-tk-s', { hasText: '"!"' }).count()).toBe(1)
    expect(await block.locator('.de-tk-f', { hasText: 'done' }).count()).toBe(1)
    // Enter on the empty last line: out of the block, into a new paragraph
    await v.selectText('console', 'start')
    await page.keyboard.press('End')
    await page.keyboard.press('Enter')
    await page.keyboard.press('Enter')
    await page.keyboard.type('Next')
    await page.waitForFunction(() => [...document.querySelectorAll('.de-p:not(.de-code)')].some((p) => p.textContent === 'Next'))
    const saved = await v.save()
    expect(saved.name).toBe('notes.md')
    expect(saved.bytes.toString('utf8')).toBe(
      MD.replace('const greeting = "Hello";\n', 'const greeting = "Hello" + "!";\ndone()\n').replace('console.log(greeting);\n```\n\n', 'console.log(greeting);\n```\n\nNext\n\n'),
    )
    // the Word document saved from it: the code, no colors
    const word = await v.downloadAs('Word document')
    const ps = await docxParas(word.bytes)
    const js = ps.find((p) => p.code === 'javascript')!
    expect(js.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')).toBe('const greeting = "Hello" + "!";\ndone()\nconsole.log(greeting);')
    expect(js.runs.every((r) => r.t !== 'text' || !r.d?.color)).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('source file details use the active text table', async () => {
    const v = await viewer({ src: 'samples/sample.ts', texts: 'de' })
    await v.page.getByTestId('de-code').waitFor()
    await v.menu('Dokumenteigenschaften')
    const details = v.page.getByRole('dialog', { name: 'Dokumenteigenschaften' })
    for (const label of ['Sprache', 'Zeilen', 'Zeichen', 'TypeScript']) {
      await details.getByText(label, { exact: true }).waitFor()
    }
    expect(v.errors).toEqual([])
  })

  test('a .ts file opens in the code view: colored, edited as text, saved as it is', async () => {
    const v = await viewer({ src: 'samples/sample.ts', onSave: true })
    const { page } = v
    const code = page.getByTestId('de-code')
    await code.waitFor()
    expect(await v.title()).toBe('sample.ts')
    expect(await page.locator('.de-badge').innerText()).toBe('TS')
    expect(await code.getAttribute('data-language')).toBe('typescript')
    expect(await page.locator('.de-page-inner').count()).toBe(0)
    expect(await page.getByTestId('de-code-toggle').count()).toBe(0)
    expect(await code.locator('.de-src-title').innerText()).toBe('TypeScript')
    expect(await code.locator('.de-src-hl .de-tk-k', { hasText: 'interface' }).count()).toBe(1)
    expect(await code.locator('.de-src-hl .de-tk-y', { hasText: 'Reading' }).count()).toBeGreaterThan(0)
    expect(await code.locator('.de-src-hl .de-tk-c').count()).toBeGreaterThan(0)
    const input = page.getByTestId('de-source-input')
    const file = readFileSync(`${SAMPLES}/sample.ts`, 'utf8')
    expect(await input.inputValue()).toBe(file)
    // view: read only; not edited, Save gives the file as it is
    expect(await input.getAttribute('readonly')).not.toBeNull()
    const n = (await v.events('save')).length
    await v.menu('Save')
    const same = await v.waitEvent('save', n + 1)
    expect(same.name).toBe('sample.ts')
    expect(Buffer.from(same.b64 as string, 'base64').equals(readFileSync(`${SAMPLES}/sample.ts`))).toBe(true)
    // edit: the text changes, the colors follow, the plain text is saved
    await v.barButton('Edit').click()
    expect(await input.getAttribute('readonly')).toBeNull()
    const edited = file.replace('const SITES', 'const PLACES').replace('SITES.includes', 'PLACES.includes')
    await input.fill(edited)
    await page.waitForFunction(() => document.querySelector('[data-testid=de-code] .de-src-hl')?.textContent?.includes('PLACES'))
    expect(await page.locator('.de-save-dirty').count()).toBe(1)
    const saved = await v.save()
    expect(saved.name).toBe('sample.ts')
    // the plain text as edited, nothing of the colors
    expect(saved.bytes.toString('utf8')).toBe(edited)
    // File → Download as: the code in a Word document (one code paragraph, no colors), as a Markdown code block
    const word = await v.downloadAs('Word document')
    expect(word.name).toBe('sample.docx')
    const ps = await docxParas(word.bytes)
    expect(ps.map((p) => p.code)).toEqual(['typescript'])
    expect(ps[0].runs.map((r) => (r.t === 'text' ? r.text : '')).join('')).toBe(edited)
    expect(ps[0].runs.every((r) => r.t !== 'text' || !r.d)).toBe(true)
    const md = await v.downloadAs('Markdown')
    expect(md.text).toStartWith('```typescript\n/**')
    expect(v.errors).toEqual([])
  })

  test('a .py file, a language hint, an unknown language; readable colors in the dark theme', async () => {
    const v = await viewer({ src: 'samples/sample.docx', theme: 'dark' })
    const { page } = v
    await openText(v, 'import os\n\n@cache\ndef home(path: str) -> str:\n    """Doc"""\n    return f"{path}/x"  # note\n', 'script.py')
    const code = page.getByTestId('de-code')
    await code.waitFor()
    expect(await code.getAttribute('data-language')).toBe('python')
    expect(await code.locator('.de-tk-m', { hasText: '@cache' }).count()).toBe(1)
    expect(await code.locator('.de-tk-f', { hasText: 'home' }).count()).toBe(1)
    const colors = await tokenColors(v, '[data-testid=de-code] .de-src-hl', '[data-testid=de-code] .de-src-scroll')
    expect(Object.keys(colors).length).toBeGreaterThanOrEqual(5)
    for (const [fg, bg] of Object.values(colors)) expect(contrast(fg, bg)).toBeGreaterThan(4.5)
    // the dark theme's colors, not the light ones
    expect(colors['de-tk-k'][0]).toBe('rgb(210, 168, 255)')
    // the host says what the file is
    await openText(v, 'SELECT id FROM users -- all\n', 'query.txt', { language: 'sql' })
    await page.waitForFunction(() => document.querySelector('[data-testid=de-code]')?.getAttribute('data-language') === 'sql')
    expect(await code.locator('.de-tk-k', { hasText: 'SELECT' }).count()).toBe(1)
    // a language with no colors: plain code
    await openText(v, 'MOVE A TO B.\n', 'prog.txt', { language: 'cobol' })
    await page.waitForFunction(() => document.querySelector('.de-src-title')?.textContent === 'Source')
    expect(await code.locator('[class^="de-tk-"]').count()).toBe(0)
    expect(await code.locator('.de-src-hl').innerText()).toContain('MOVE A TO B.')
    expect(v.errors).toEqual([])
  })

  test('a source file keeps its bytes when not edited, its byte order mark and CRLF line breaks when edited', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true, editable: true })
    const { page } = v
    const text = '\uFEFFx = 1\r\ny = 2\r\n'
    await openText(v, text, 'crlf.py')
    const input = page.getByTestId('de-source-input')
    await input.waitFor()
    expect(await input.inputValue()).toBe('x = 1\ny = 2\n')
    const n = (await v.events('save')).length
    await v.menu('Save')
    const same = await v.waitEvent('save', n + 1)
    expect(Buffer.from(same.b64 as string, 'base64').equals(Buffer.from(text, 'utf8'))).toBe(true)
    await input.fill('x = 1\ny = 3\n')
    const saved = await v.save()
    expect(saved.name).toBe('crlf.py')
    expect(saved.bytes.toString('utf8')).toBe('\uFEFFx = 1\r\ny = 3\r\n')
    expect(v.errors).toEqual([])
  })

  test('<office-viewer language>: the hint from the element', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    await v.page.evaluate(() => {
      const wc = document.getElementById('wc')!
      wc.setAttribute('language', 'python')
      wc.setAttribute('src', 'samples/sample.ts')
    })
    const code = v.page.locator('#wc [data-testid=de-code]')
    await code.waitFor()
    expect(await code.getAttribute('data-language')).toBe('python')
  })
})

describe('indenting in the source editor (#389)', () => {
  const T = 'def total(items):\n\tsum = 0\n\tfor i in items:\n\t\tsum += i\n\treturn sum\n'
  const edit = async (text: string, name: string) => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true, editable: true })
    await openText(v, text, name)
    const input = v.page.getByTestId('de-source-input')
    await input.waitFor()
    const select = (a: number, b = a) => input.evaluate((e: HTMLTextAreaElement, [a, b]) => (e.focus(), e.setSelectionRange(a, b)), [a, b] as const)
    const selected = () => input.evaluate((e: HTMLTextAreaElement) => e.value.slice(e.selectionStart, e.selectionEnd))
    return { v, input, select, selected, key: (k: string) => v.page.keyboard.press(k) }
  }

  test('Tab moves the selected lines in, Shift+Tab out, each in one step of undo; the lines stay selected', async () => {
    const { v, input, select, selected, key } = await edit(T, 'cart.py')
    await select(T.indexOf('\tsum = 0'), T.indexOf('\treturn') - 1)
    await key('Tab')
    const inner = '\t\tsum = 0\n\t\tfor i in items:\n\t\t\tsum += i'
    expect(await input.inputValue()).toBe(`def total(items):\n${inner}\n\treturn sum\n`)
    expect(await selected()).toBe(inner)
    await key('Shift+Tab')
    expect(await input.inputValue()).toBe(T)
    await key('ControlOrMeta+z')
    expect(await input.inputValue()).toBe(`def total(items):\n${inner}\n\treturn sum\n`)
    await key('ControlOrMeta+z')
    expect(await input.inputValue()).toBe(T)
    expect(v.errors).toEqual([])
  })

  test('thousands of lines go in at once, as they are, in one step of undo', async () => {
    const text = Array.from({ length: 3000 }, (_, i) => `${i % 7 ? '\t' : ''}if (a[${i}] < b && c > "d" &amp; '\u00a0') {}  <b>é\u{1f600}</b>`).join('\n') + '\n\n'
    const { v, input, selected, key } = await edit(text, 'long.ts')
    await input.focus()
    await key('ControlOrMeta+a')
    // (line by line this took many seconds; the drawing of the lines is not counted)
    const took = await input.evaluate((e) => {
      const t = performance.now()
      e.dispatchEvent(new KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true }))
      return performance.now() - t
    })
    const moved = text.replace(/^(?=.)/gm, '\t')
    expect(await input.inputValue()).toBe(moved)
    expect(took).toBeLessThan(3000)
    expect((await selected()).split('\n').length).toBeGreaterThanOrEqual(3000)
    await key('ControlOrMeta+z')
    expect(await input.inputValue()).toBe(text)
    expect(v.errors).toEqual([])
  })

  test("Tab at the caret types the file's own indentation; Shift+Tab takes it away, down to nothing", async () => {
    const { v, input, select, key } = await edit('a {\n    b\n}\n', 'x.ts')
    await select(12)
    await key('Tab')
    expect(await input.inputValue()).toBe('a {\n    b\n}\n    ')
    await key('Shift+Tab')
    expect(await input.inputValue()).toBe('a {\n    b\n}\n')
    expect(await input.evaluate((e) => e === document.activeElement)).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('Enter after an opening bracket goes a level in, a closing one after the caret to its own line', async () => {
    const { v, input, select, key } = await edit('if (a) {}\n', 'x.ts')
    await select(8)
    await key('Enter')
    await v.page.keyboard.type('b')
    expect(await input.inputValue()).toBe('if (a) {\n  b\n}\n')
    expect(v.errors).toEqual([])
  })

  test('Escape, then Tab or Shift+Tab, leaves the editor and changes nothing', async () => {
    for (const k of ['Tab', 'Shift+Tab']) {
      const { v, input, select, key } = await edit(T, 'cart.py')
      await select(0)
      await key('Escape')
      await key(k)
      expect(await input.evaluate((e) => e === document.activeElement)).toBe(false)
      expect(await input.inputValue()).toBe(T)
      expect(v.errors).toEqual([])
    }
  })
})

describe('a long source file (#458)', () => {
  const N = 22_000
  const text = Array.from({ length: N }, (_, i) => (i === 15_000 ? `w=${'1+'.repeat(400)}1` : `x=${i}+y`)).join('\n')
  /** how much wider and higher than the textarea its text is */
  const over = (v: Viewer) => v.page.getByTestId('de-source-input').evaluate((t) => [t.scrollWidth - t.clientWidth, t.scrollHeight - t.clientHeight])

  test('the lines in view alone are colored, a key draws no more in a long file, and the textarea fits all of it', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    const { page } = v
    await openText(v, text, 'long.js')
    const input = page.getByTestId('de-source-input')
    await input.waitFor()
    const colored = () => page.locator('.de-src-hl .de-tk-n').count()
    expect(await colored()).toBeGreaterThan(20)
    expect(await colored()).toBeLessThan(200)
    // as wide and as high as the whole text: the widest line is far out of view
    expect(await over(v)).toEqual([0, 0])
    expect(await page.locator('.de-src-lines').innerText()).toContain('22,000')

    // what one key changes of what is drawn
    await input.evaluate((e: HTMLTextAreaElement) => {
      e.focus()
      e.setSelectionRange(0, 0)
      const seen = ((window as unknown as { __drawn: MutationRecord[] }).__drawn = [] as MutationRecord[])
      const mo = new MutationObserver((r) => seen.push(...r))
      for (const s of ['.de-src-hl', '.de-src-gutter']) mo.observe(document.querySelector(s)!, { subtree: true, childList: true, characterData: true, attributes: true })
    })
    await page.keyboard.type('a')
    await page.waitForFunction(() => document.querySelector('.de-src-hl')!.textContent!.startsWith('ax=0'))
    const changed = await page.evaluate(() => (window as unknown as { __drawn: MutationRecord[] }).__drawn.length)
    expect(changed).toBeGreaterThan(0)
    expect(changed).toBeLessThan(20)

    // the end of the text: its lines are colored and numbered, where the textarea has them
    await page.locator('.de-src-scroll').evaluate((e) => (e.scrollTop = e.scrollHeight))
    await page.waitForFunction((n) => [...document.querySelectorAll('.de-src-hl .de-tk-n')].some((e) => e.textContent === n), String(N - 1))
    expect(await colored()).toBeLessThan(200)
    expect(await over(v)).toEqual([0, 0])
    const last = await page.evaluate(() => {
      const spans = document.querySelectorAll('.de-src-hl .de-tk-n')
      const range = spans[spans.length - 1].getBoundingClientRect()
      const t = document.querySelector('[data-testid=de-source-input]')!.getBoundingClientRect()
      // (from the bottom of the text: the last line)
      return t.bottom - 10 - (range.top + range.bottom) / 2
    })
    expect(Math.abs(last - 10)).toBeLessThan(3)

    // a higher window: what comes into view is colored
    await page.locator('.de-src-scroll').evaluate((e) => (e.scrollTop = 0))
    await page.setViewportSize({ width: 1600, height: 2400 })
    await page.waitForFunction(() => {
      const bottom = document.querySelector('.de-src-scroll')!.getBoundingClientRect().bottom
      const last = [...document.querySelectorAll('.de-src-hl .de-tk-n')].at(-1)
      return !!last && last.getBoundingClientRect().bottom > bottom
    })
    expect(v.errors).toEqual([])
  })

  test('a file opened while the viewer is not shown is as wide as its widest line when it is', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    const { page } = v
    await page.evaluate(() => (document.getElementById('root')!.style.display = 'none'))
    await openText(v, [...Array(400).fill('x = 1'), `// ${'w'.repeat(600)}`, ...Array(400).fill('x = 1')].join('\n'), 'hidden.js')
    await page.getByTestId('de-source-input').waitFor({ state: 'attached' })
    await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))))
    await page.evaluate(() => (document.getElementById('root')!.style.display = ''))
    expect(await page.locator('.de-src-scroll').evaluate((e) => e.scrollWidth)).toBeGreaterThan(4000)
    expect(await over(v)).toEqual([0, 0])
    await page.locator('.de-src-hl .de-tk-c, .de-src-hl .de-tk-n').first().waitFor({ state: 'attached' })
    expect(v.errors).toEqual([])
  })

  test('the widest line sizes the text, whatever it is written in', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true }, { viewport: { width: 1200, height: 800 } })
    const { page } = v
    // (a canvas makes the second line narrower than the page lays it out: nothing is to be told from one)
    const odd = `// ${'ア⸻\u0e49'.repeat(40)}`
    await openText(v, ['x', odd, ...Array(300).fill('x'), `// ${'中'.repeat(30)}`].join('\n'), 'wide.js')
    await page.getByTestId('de-source-input').waitFor()
    // one more line, far from view, between what a canvas says of that line and what it is
    const between = await page.evaluate((line) => {
      const hl = document.querySelector<HTMLElement>('.de-src-hl')!
      const cs = getComputedStyle(hl)
      const ctx = document.createElement('canvas').getContext('2d')!
      ctx.font = `${cs.fontSize} ${cs.fontFamily}`
      const span = hl.appendChild(document.createElement('span'))
      span.textContent = line
      const laid = span.getBoundingClientRect().width
      span.textContent = 'a'.repeat(100)
      const each = span.getBoundingClientRect().width / 100
      span.remove()
      return { laid, guessed: ctx.measureText(line).width, each }
    }, odd)
    const decoy = 'a'.repeat(Math.round((between.laid + Math.min(between.laid, between.guessed)) / 2 / between.each))
    await openText(v, ['x', odd, ...Array(300).fill('x'), decoy].join('\n'), 'odd.js')
    await page.waitForFunction((t) => document.querySelector<HTMLTextAreaElement>('[data-testid=de-source-input]')?.value.endsWith(t), decoy)
    await page.locator('.de-src-scroll').evaluate((e) => (e.scrollTop = 3000))
    // (the odd line gone from what is colored: nothing but its own text stands for its width)
    await page.waitForFunction(() => ![...document.querySelectorAll('.de-src-hl span')].some((e) => e.textContent!.includes('ア')))
    expect(await over(v)).toEqual([0, 0])
    expect(v.errors).toEqual([])
  })

  test("a host's word spacing and line height: the drawn text is laid out as the textarea's", async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    const { page } = v
    await page.addStyleTag({ content: '.de-src-gutter, .de-src-hl, .de-src-input { line-height: 28px } .de-src-hl, .de-src-input { word-spacing: 12px }' })
    await openText(v, `${text}\n${'b '.repeat(300)}`, 'long.js')
    await page.getByTestId('de-source-input').waitFor()
    expect(await over(v)).toEqual([0, 0])
    await page.locator('.de-src-scroll').evaluate((e) => (e.scrollTop = 5000 * 28))
    await page.waitForFunction(() => [...document.querySelectorAll('.de-src-hl .de-tk-n')].some((e) => e.textContent === '5000'))
    const off = await page.evaluate(() => {
      const t = document.querySelector('[data-testid=de-source-input]')!.getBoundingClientRect()
      const num = [...document.querySelectorAll('.de-src-hl .de-tk-n')].find((e) => e.textContent === '5000')!.getBoundingClientRect()
      return (num.top + num.bottom) / 2 - (t.top + 10 + 5000.5 * 28)
    })
    expect(Math.abs(off)).toBeLessThan(3)
    expect(v.errors).toEqual([])
  })

  // a minified file: what a key costs is what the line costs to lay out, and no more
  test('a key in a very long line has it written out once, measured by nothing else, and keeps no copy of it', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    const { page } = v
    const LONG = 400_000
    await openText(v, 'var a=1;'.repeat(LONG / 8), 'min.js')
    const input = page.getByTestId('de-source-input')
    await input.waitFor()
    await input.evaluate((e: HTMLTextAreaElement) => (e.focus(), e.setSelectionRange(0, 0)))
    const type = async (n: number) => {
      for (let i = 0; i < n; i++) {
        await page.keyboard.type('b')
        await page.evaluate(() => new Promise((r) => requestAnimationFrame(r)))
      }
    }
    await type(5)
    await page.evaluate(() => {
      const w = window as unknown as { __work: { written: number; measured: number; kept: number } }
      w.__work = { written: 0, measured: 0, kept: 0 }
      // (a text of the line's length filed in a map stays in memory when the next key has made another)
      const set = Map.prototype.set
      Map.prototype.set = function (k, x) {
        if (typeof k === 'string' && k.length > 100_000) w.__work.kept += k.length
        return set.call(this, k, x)
      }
      new MutationObserver((list) => {
        for (const m of list)
          if (m.type === 'characterData') w.__work.written += m.target.textContent!.length
          else for (const n of m.addedNodes) w.__work.written += n.textContent!.length
      }).observe(document.querySelector('.de-src-hl')!, { subtree: true, childList: true, characterData: true })
      const measure = CanvasRenderingContext2D.prototype.measureText
      CanvasRenderingContext2D.prototype.measureText = function (s: string) {
        w.__work.measured += s.length
        return measure.call(this, s)
      }
    })
    await type(20)
    const work = await page.evaluate(() => (window as unknown as { __work: { written: number; measured: number; kept: number } }).__work)
    // characters handled for each one of the line: once, where it is drawn
    expect(work.written / (20 * LONG)).toBeLessThan(1.1)
    expect(work.measured).toBeLessThan(LONG)
    expect(work.kept).toBe(0)
    expect(v.errors).toEqual([])
  })
})
