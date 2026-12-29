/** A document that says how it may be changed is followed: read-only, comments, tracked changes; a signature (#296) */
import { expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

const src = async (settings: string) => {
  const docx = await bareDocx(para('The agreed text'), {
    files: { 'word/settings.xml': wordPart('settings', settings) },
    rels: '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
  })
  return `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await docx.arrayBuffer()).toString('base64')}`
}
const protect = (edit: string, more = '') => `<w:documentProtection w:edit="${edit}" w:enforcement="1" ${more}/>`
const open = async (settings: string, props: Record<string, unknown> = {}) => {
  const v = await viewer({ src: await src(settings), name: 'case.docx', editable: true, onSave: true, ...props })
  await v.page.locator('.de-page .de-p').first().waitFor()
  return v
}
const text = async (v: Awaited<ReturnType<typeof viewer>>) => (await v.page.locator('.de-page .de-p').first().innerText()).trim()
const xmlOf = async (v: Awaited<ReturnType<typeof viewer>>) => (await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')

test('one that asks for tracking opens with it on; it can be turned off (#296)', async () => {
  const v = await open('<w:trackRevisions/>')
  await v.selectText('agreed', 'end')
  await v.page.keyboard.type(' new')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('agreed new'))
  expect(await xmlOf(v)).toMatch(/<w:ins [^>]*>.*new.*<\/w:ins>/)
  await v.btn('Track changes').click()
  await v.selectText('text', 'end')
  await v.page.keyboard.type(' plain')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('text plain'))
  expect(await xmlOf(v)).not.toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*plain/)
})

test('one that takes tracked changes only: tracking stays on (#296)', async () => {
  const v = await open(protect('trackedChanges'))
  await v.page.getByText('every change to be tracked').waitFor()
  expect(await v.btn('Track changes').isDisabled()).toBe(true)
  await v.selectText('agreed', 'end')
  await v.page.keyboard.type(' new')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('agreed new'))
  expect(await xmlOf(v)).toMatch(/<w:ins [^>]*>.*new.*<\/w:ins>/)
})

test('a read-only one is not edited, and says why; without a password it can be all the same (#296)', async () => {
  const v = await open(protect('readOnly'))
  await v.page.getByText('it can only be read').waitFor()
  expect(await v.page.locator('.de-page [contenteditable], .de-pages[contenteditable]').count()).toBe(0)
  await v.selectText('agreed')
  await v.page.keyboard.type('X')
  expect(await text(v)).toBe('The agreed text')
  await v.page.getByRole('button', { name: 'Edit anyway' }).click()
  await v.page.locator('.de-pages[contenteditable]').waitFor()
  await v.selectText('agreed')
  await v.page.keyboard.type('new')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('The new text'))
  expect(v.errors).toEqual([])
})

test('with a password there is no way around; comments are made where they are what is allowed (#296)', async () => {
  const v = await open(protect('comments', 'w:hash="abc=" w:salt="x"'))
  await v.page.getByText('only comments can be added').waitFor()
  expect(await v.page.getByRole('button', { name: 'Edit anyway' }).count()).toBe(0)
  expect(await v.page.locator('.de-pages[contenteditable]').count()).toBe(0)
  await v.selectText('agreed')
  await v.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('Is it?')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page [data-cm]').length > 0)
  expect(await xmlOf(v)).toContain('commentRangeStart')
})
