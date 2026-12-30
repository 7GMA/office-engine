/** What is in a link that is taken off or changed (#633): a field in it stays a field */
import { afterEach, describe, expect, test } from 'bun:test'
import { bareDocx } from './docx-builder'
import { clients, field, openBlob, p, parts, run } from './docx-holds'
import { problems } from './docx-valid'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const NEW = 'https://new.example/b'
const link = (inside: string) => field('HYPERLINK "https://old.example/a"', inside)
const line = (inside: string) => p(run('See '), inside, run(' now'))

async function open(body: string) {
  const d = await openBlob(await bareDocx(body))
  const save = async () => {
    const { body } = await parts((await d.client.call('save')) as Blob)
    expect(problems(`<w:body>${body}</w:body>`)).toEqual([])
    return body
  }
  return { ...d, save }
}

describe('only the field that is the link goes', () => {
  const inner = field('PAGEREF _Toc1 \\h', run('7'))
  for (const [name, body, stays] of [
    ['a page number in it', line(link(run('page ') + inner)), /PAGEREF/],
    ['nothing but a field in it', line(link(inner)), /PAGEREF/],
    ['an entry of a table of contents of one line', p(field('TOC \\o "1-3"', link(run('Chapter') + '<w:r><w:tab/></w:r>' + inner))), /TOC [^]*PAGEREF/],
    ['in the result of another field', line(field('IF 1 = 1', link(run('page 7')))), /IF 1 = 1/],
  ] as const)
    for (const url of [null, NEW])
      test(`${name}: ${url ? 'a new address' : 'taken off'}`, async () => {
        const d = await open(body)
        const [was, marks] = [await d.save(), (x: string) => x.match(/fldCharType="\w+"/g)!.length]
        await d.ed.setLink(url, d.sel(d.text().search(/[Cp7]/), d.text().indexOf('7') + 1))
        await d.settle()
        const now = await d.save()
        expect(now).not.toContain('HYPERLINK')
        expect(now).toMatch(stays)
        expect(marks(now)).toBe(marks(was) - 3)
        expect(now.includes('<w:hyperlink ')).toBe(!!url)
        d.ed.undo()
        await d.settle()
        expect(await d.save()).toBe(was)
      })
})
