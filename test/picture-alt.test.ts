/** a picture of a message or a web page that is not loaded: its alternative text stands for it, in its link (#275) */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { htmlToParas } from '../src/core/html'
import { mergeSource } from '../src/core/plainmerge'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml } from '../src/react/file/text'
import { utf8 } from './mail-builder'

async function blocksOf(text: string, name: string): Promise<Block[]> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new Blob([utf8(text) as Uint8Array<ArrayBuffer>]), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}
/** every paragraph of the document, those of its tables too */
const paras = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => paras(c.blocks))) : []))
/** their text, a link as `text→address`, a picture as `<img>` */
const read = (blocks: Block[]) => paras(blocks).map((p) => p.runs.map((r) => (r.t === 'text' ? r.text + (r.href ? `→${r.href}` : '') : r.t === 'img' ? '<img>' : '')).join(''))
const mail = async (html: string) => {
  const all = read(await blocksOf(['From: a@x.org', 'Subject: S', 'Content-Type: text/html; charset=utf-8', '', html].join('\r\n'), 'a.eml'))
  return all.slice(all.findIndex((t) => t.startsWith('START')) + 1)
}
const START = '<p>START</p>'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP4z8DAwMDAxMDAwMDAAAANHQEDK+mmyAAAAABJRU5ErkJggg=='

describe('a mail message', () => {
  test('a picture button is its words, still linked; a picture in a sentence is in the sentence', async () => {
    const html = `${START}<a href="https://example.invalid/confirm"><img src="https://example.invalid/btn.png" alt="Confirm your booking" width="200" height="40"></a><p>Bye <img src="https://example.invalid/l.png" alt="Acme &amp; Co"></p>`
    expect(await mail(html)).toEqual(['[Confirm your booking]→https://example.invalid/confirm', 'Bye [Acme & Co]'])
  })

  test('in the cells of a newsletter, one word for each picture', async () => {
    const html = `${START}<table><tr><td><table border="1"><tr><td><a href="https://e.invalid/1"><img src="//e.invalid/1.png" alt="Track\r\n  your parcel"></a></td><td><img src="https://e.invalid/2.png" alt="Map"></td></tr></table></td></tr></table>`
    expect(await mail(html)).toEqual(['[Track your parcel]→https://e.invalid/1', '[Map]'])
  })

  test('nothing for a tracking pixel, a spacer, a hidden picture, or one without words', async () => {
    const pics = ['width="1" height="1" alt="open"', 'style="width:1px;height:1px" alt="open"', 'width="0" alt="open"', 'width="600" height="1" alt="line"', 'style="display: none" alt="phone"', 'width="90"', 'alt=""', 'alt="  "']
    expect(await mail(`${START}<p>a${pics.map((p) => `<img src="https://t.invalid/p.gif" ${p}>`).join('')}b</p>`)).toEqual(['ab'])
    // (a width of 10, 100 % or 1.5em is none of these)
    expect(await mail(`${START}<p>${['width="10"', 'width="100%"', 'style="width:1.5em"', 'width="1%"'].map((p, i) => `<img src="https://t.invalid/p.gif" ${p} alt="${i}">`).join('')}</p>`)).toEqual(['[0][1][2][3]'])
  })

  test('a picture the message carries is shown as before; one it lacks, or that cannot be drawn, is its words', async () => {
    const html = `${START}<p><img src="${PNG}" alt="Logo"><img src="cid:gone" alt="Signature"><a href="https://e.invalid/"><img src="data:image/png;base64,AAAA" alt="Broken"></a></p>`
    expect(await mail(html)).toEqual(['<img>[Signature][Broken]→https://e.invalid/'])
  })

  test('a link that runs script is no link, and the text says nothing more than it is', async () => {
    expect(await mail(`${START}<p><a href="javascript:alert(1)"><img src="https://e.invalid/a.png" alt="<b>Pay</b>"></a></p>`)).toEqual(['[<b>Pay</b>]'])
  })
})

describe('an HTML file', () => {
  const HTML = `<!doctype html>\n<html><body>\n<p>Hello</p>\n<a href="https://e.invalid/go"><img src="btn.png" alt="Go on"></a>\n<p>Bye <img src="${PNG}" alt="Acme"></p>\n<p>Last</p>\n</body></html>\n`
  const save = (blocks: Block[]) => mergeSource(HTML, blocks, (bs) => docxBodyHtml(bs))
  const type = (blocks: Block[], text: string) => {
    const run = paras(blocks).flatMap((p) => p.runs).find((r) => r.t === 'text' && r.text.startsWith(text))!
    ;(run as { text: string }).text += '!'
  }

  test('shows the words of its pictures; not edited, or edited elsewhere, it keeps the pictures', async () => {
    const blocks = await blocksOf(HTML, 'a.html')
    expect(read(blocks)).toEqual(['Hello', '[Go on]→https://e.invalid/go', 'Bye [Acme]', 'Last'])
    expect(save(blocks)).toBe(HTML)
    type(blocks, 'Last')
    const out = save(blocks)!
    expect(out).toContain('<p>Last!</p>')
    for (const keep of ['<a href="https://e.invalid/go"><img src="btn.png" alt="Go on"></a>', `<p>Bye <img src="${PNG}" alt="Acme"></p>`]) expect(out).toContain(keep)
  })

  test('typed in beside a picture, the paragraph is written as it is shown', async () => {
    const blocks = await blocksOf(HTML, 'a.html')
    type(blocks, 'Bye')
    const out = save(blocks)!
    expect(out).toContain('Bye [Acme]!')
    expect(out).toContain('<img src="btn.png" alt="Go on">')
  })
})

test('a picture pasted from a page is left out, as before', () => {
  expect(htmlToParas('<p>a<img src="https://e.invalid/a.png" alt="A">b</p>', false, { tables: true, paste: true }).map((p) => p.runs.length)).toEqual([2])
})
