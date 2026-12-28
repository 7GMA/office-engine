import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const openText = (v: Viewer, text: string, name: string) => v.page.evaluate(([t, n]) => window.__setProps({ src: new Blob([t]), name: n }), [text, name] as const)

describe('text files the viewer has no colors for (#388)', () => {
  test('open as code, not as a page or a table', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true })
    const code = v.page.getByTestId('de-code')
    const input = v.page.getByTestId('de-source-input')
    const files: [name: string, text: string, language: string][] = [
      ['a.php', '<?php\n$x = "<b>bold</b>";\n$total = 1234.5;\necho $x . $total;\n', 'PHP'],
      ['pair.rb', 'x = f(a, b)\ny = g(c, d)\n', 'Ruby'],
      ['data.jsonl', '{"id":1,"name":"Alpha"}\n{"id":2,"name":"Beta"}\n', 'JSON'],
      ['go.sum', 'a, b\nc, d\n', 'Source'],
    ]
    for (const [name, text, language] of files) {
      await openText(v, text, name)
      await v.page.waitForFunction((n) => document.querySelector('.de-bar .de-title')?.textContent === n, name)
      await code.waitFor({ timeout: 10_000 })
      expect(await input.inputValue()).toBe(text)
      expect(await code.locator('.de-src-title').innerText()).toBe(language)
      expect(await v.page.locator('.de-page-inner, .de-grid').count()).toBe(0)
    }
    expect(v.errors).toEqual([])
  })

  test('a Dockerfile is edited as text and saved under its name', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true, editable: true })
    await openText(v, 'FROM node:22\nRUN npm ci\n', 'Dockerfile')
    const input = v.page.getByTestId('de-source-input')
    await input.waitFor({ timeout: 10_000 })
    await input.fill('FROM node:24\nRUN npm ci\n')
    const saved = await v.save()
    // (not Dockerfile.txt)
    expect(saved.name).toBe('Dockerfile')
    expect(saved.bytes.toString('utf8')).toBe('FROM node:24\nRUN npm ci\n')
  })

  test('Rename: a file without an extension is called what is typed, another keeps its own', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true, editable: true })
    const input = v.page.locator('.de-dialog input')
    const rename = async (from: string, shown: string, to: string, saved: string) => {
      await openText(v, 'a\n', from)
      await v.page.waitForFunction((n) => document.querySelector('.de-bar .de-title')?.textContent === n, from)
      await v.page.getByTestId('de-source-input').waitFor({ timeout: 10_000 })
      await v.menu('Rename…')
      expect(await input.inputValue()).toBe(shown)
      await input.fill(to)
      await v.page.locator('.de-dialog button', { hasText: 'Rename' }).click()
      await input.waitFor({ state: 'detached' })
      expect(await v.title()).toBe(saved)
      expect((await v.events('rename')).at(-1)?.name).toBe(saved)
      expect((await v.save()).name).toBe(saved)
      // (and again, from the name it has now)
      await v.menu('Rename…')
      expect(await input.inputValue()).toBe(shown === from ? saved : saved.replace(/\.[^.]+$/, ''))
      await v.page.keyboard.press('Escape')
    }
    await rename('Dockerfile', 'Dockerfile', 'Dockerfile.prod', 'Dockerfile.prod')
    await rename('Makefile', 'Makefile', 'notes.docx', 'notes.docx')
    await rename('.gitignore', '.gitignore', '.dockerignore', '.dockerignore')
    await rename('a.php', 'a', 'b.php', 'b.php')
    await rename('a.rb', 'a', 'v1.2', 'v1.2.rb')
    expect(v.errors).toEqual([])
  })
})
