/** a picture of a message or a web page that is not loaded: its alternative text stands for it, in its link (#275) */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { ENDS_TEXT, htmlToParas, SKIP } from '../src/core/html'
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

  test('the size of the style holds, not that of the attribute', async () => {
    const pics = ['width="1" style="width:200px"', 'width="1" height="1" style="width:100%;height:auto"', 'width="200" style="width:1px"', 'height="90" style="height:0"']
    expect(await mail(`${START}<p>a${pics.map((p, i) => `<img src="https://t.invalid/p.gif" ${p} alt="${i}">`).join('')}</p>`)).toEqual(['a[0][1]'])
  })

  test('nothing for a picture in something that is not shown', async () => {
    const pic = (n: number) => `<img src="https://t.invalid/p.gif" alt="${n}">`
    const hidden = ['style="display:none"', 'style="DISPLAY : none !important"', 'hidden', 'style="visibility:hidden"', 'style="opacity:0"', 'style="max-height:0;overflow:hidden"', 'style="height:0px;overflow:hidden;mso-hide:all"', 'style="max-width:0.0em;overflow-x:hidden"']
    for (const how of hidden) {
      expect((await mail(`${START}<div ${how}><p><b>${pic(1)}</b></p></div><p>${pic(2)}</p>`)).join('')).toBe('[2]')
      expect((await mail(`${START}<table border="1"><tr ${how}><td>x${pic(1)}</td></tr><tr><td ${how}>y${pic(1)}</td><td>${pic(2)}</td></tr></table>`)).filter(Boolean).join()).toBe('x,y,[2]')
      expect((await mail(`${START}<table ${how}><tr><td>x${pic(1)}</td></tr></table>`)).filter(Boolean).join()).toBe('x')
    }
    // (letters of no size, a box as high as what is in it, a height of 0 that cuts nothing off: these are shown)
    const shown = ['style="font-size:0;line-height:0"', 'style="height:auto;overflow:hidden"', 'style="height:0"', 'style="max-height:0.5em;overflow:hidden"', 'style="display:block"', 'style="opacity:0.5"', 'style="mso-hide:all"', 'style="width:100%;overflow:hidden"']
    for (const how of shown) expect(await mail(`${START}<div ${how}>${pic(1)}</div>`)).toEqual(['[1]'])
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

describe('an HTML file edited in its last paragraph', () => {
  // every element of HTML, those of old pages too, and one of no meaning
  const ELEMENTS =
    'a abbr acronym address applet article aside audio b bdi bdo big blink blockquote body button canvas caption center cite code data datalist dd del details dfn dialog dir div dl dt em fieldset figcaption figure font footer form frameset h1 h2 h3 h4 h5 h6 head header hgroup hr html i iframe ins kbd label legend li listing main map mark marquee menu meter nav nobr noembed noframes noscript object ol optgroup option output p picture plaintext pre progress q ruby s samp script search section select slot small span strike strong style sub summary sup svg table tbody td template textarea tfoot th thead time title tr tt u ul var video xmp x-custom'.split(' ')
  const shapes: Record<string, (t: string, x: string) => string> = {
    'alone, with text after it': (t, x) => `<${t}>${x}</${t}>\nWelcome`,
    'after text': (t, x) => `Welcome\n<${t}>${x}</${t}>`,
    'in a sentence': (t, x) => `Hi <${t}>${x}</${t}> there`,
    'empty, in a sentence': (t) => `Hi <${t}></${t}> there`,
    'in a paragraph that is not ended': (t, x) => `<p>Hi <${t}>${x}</${t}> there`,
    'in a box': (t, x) => `<div>Hi <${t}>${x}</${t}> there</div>`,
    'around a paragraph and text': (t, x) => `<${t}>one<p>two</p>${x}</${t}>three`,
  }
  const edited = async (body: string) => {
    const src = `<!doctype html>\n<head>\n<title>T</title><style>p { color: red }</style></head>\n<body class="k">\n${body}\n<p id="z">LAST</p>\n</body>\n`
    const blocks = await blocksOf(src, 'a.html')
    const last = paras(blocks).at(-1)!.runs[0] as { text: string }
    last.text += '!'
    const out = mergeSource(src, blocks, (bs) => docxBodyHtml(bs))
    const [before, after] = src.split('<p id="z">LAST</p>')
    return out?.startsWith(before) && out.endsWith(after) && out.slice(before.length, -after.length).includes('LAST!') ? 'kept' : out
  }

  test('keeps the rest of its source as it is, whatever elements it has: the reader ends a paragraph where the source is cut', async () => {
    for (const t of [...ENDS_TEXT, ...SKIP]) expect(ELEMENTS.concat('meta', 'link')).toContain(t.toLowerCase())
    const lost: string[] = []
    for (const t of ELEMENTS) for (const [name, of] of Object.entries(shapes)) for (const x of ['<img src="l.png" alt="Acme">', 'Acme']) if ((await edited(of(t, x))) !== 'kept') lost.push(`${t} ${name}: ${x}`)
    expect(lost).toEqual([])
  })

  test('also with ends that nothing opened, a head that is not ended, and scripts between', async () => {
    for (const body of ['<center><img src="logo.png" alt="Acme"></center>\nWelcome', 'a</div>b', 'a</center></nav>b', '<div><nav>a</div>b</nav>c', 'a<script>x()</script>b<style>i{}</style>\n<div>c</div>', 'a<template><p>no</p></template>', '<form>a<center>b</center>c</form>d', '<ul>a<li>b</ul>c']) expect([body, await edited(body)]).toEqual([body, 'kept'])
  })
})

test('an element that ends a paragraph makes none in an item or a heading that has no text yet', () => {
  const read = (html: string) => htmlToParas(html, false).map((p) => [p.heading ?? p.list ?? '', p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')].join(':'))
  expect(read('<ul><li>\n<center>a</center></li><li><nav></nav>b</li></ul><h1> <center>c</center></h1>')).toEqual(['bullet:a', 'bullet:b', '1:c'])
  expect(read('a<center>b</center>c<hr>d<ul>e<li>f</li></ul>g')).toEqual([':a', ':b', ':c', ':d', ':e', 'bullet:f', ':g'])
})

test('a picture pasted from a page is left out, as before', () => {
  expect(htmlToParas('<p>a<img src="https://e.invalid/a.png" alt="A">b</p>', false, { tables: true, paste: true }).map((p) => p.runs.length)).toEqual([2])
})
