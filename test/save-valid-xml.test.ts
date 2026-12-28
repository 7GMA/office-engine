/**
 * Parts that are valid XML and not written as Office writes them: a save patches them as text, and must change the
 * cells and the paragraphs that were edited and no others.
 */
import { describe, expect, test } from 'bun:test'
import { paraSpec } from '../src/core/docx/spec'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { plainXml, plainStream, declareNamespaces } from '../src/core/xmlform'
import { buildDeck, fullDeck, slideXml, sp } from './pptx-delete-deck'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const SHEET = 'xl/worksheets/sheet1.xml'
const PLAIN_ROWS = () => rows([['Item', 'Qty'], ['Pen', 1], ['Ink', 2]]) + rows([['Total', 3]], 5)
const plainBook = () => book({ sheets: [{ name: 'S', rows: PLAIN_ROWS() }] })

/** the package with the part at `path` written by `change` (text: written as UTF-8; bytes: as they are) */
async function rewritten(src: Blob, path: string, change: (xml: string) => string | Uint8Array): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(src))
  const parts = new Map<string, Uint8Array | string>()
  for (const e of zip.list()) parts.set(e.name, e.name === path ? change(await zip.text(e.name)) : await zip.bytes(e.name))
  return writeZip(parts, src.type)
}

const utf16 = (xml: string, big = false) => {
  const s = xml.replace('UTF-8', 'UTF-16')
  const out = new Uint8Array(2 + s.length * 2)
  const v = new DataView(out.buffer)
  v.setUint16(0, 0xfeff, !big)
  for (let i = 0; i < s.length; i++) v.setUint16(2 + i * 2, s.charCodeAt(i), !big)
  return out
}

const CELLS = ['A1', 'B1', 'A2', 'B2', 'A3', 'B3', 'A4', 'B4', 'A5', 'B5', 'A6', 'B6', 'A7', 'B7', 'C3', 'C6']
async function grid(o: Opened) {
  const out: Record<string, string> = {}
  for (const ref of CELLS) out[ref] = await o.shown(0, Number(ref.slice(1)) - 1, ref.charCodeAt(0) - 65)
  return out
}

const VARIANTS: Record<string, (x: string) => string | Uint8Array> = {
  'single quotes': (x) => x.replace(/="([^"'<>]*)"/g, "='$1'"),
  'a space before > of closing tags': (x) => x.replace(/<\/([\w:]+)>/g, '</$1 >'),
  'a line break before > of closing tags': (x) => x.replace(/<\/([\w:]+)>/g, '</$1\n>'),
  'space before > of opening tags': (x) => x.replace(/<(\w[^<>]*?[^/<>])>/g, '<$1 >'),
  'blanks around =': (x) => x.replace(/ (\w+)="/g, ' $1 = "'),
  'comments and instructions between rows': (x) => x.replace(/<row /g, '<!-- <row r="9"> </sheetData> --><?tool </row> ?><row '),
  CDATA: (x) => x.replace(/<t>([^<]*)<\/t>/g, '<t><![CDATA[$1]]></t>'),
  'character references': (x) => x.replace(/r="([A-Z])(\d+)"/g, (_m, c: string, n: string) => `r="&#${c.charCodeAt(0)};${n}"`),
  'UTF-16 little endian': (x) => utf16(x),
  'UTF-16 big endian': (x) => utf16(x, true),
  'another prefix': (x) => x.replace(/<(\/?)(worksheet|sheetData|row|c|v|is|t)\b/g, '<$1x:$2').replace('xmlns=', 'xmlns:x='),
  'attributes in another order': (x) => x.replace(/<c r="(\w+)" t="(\w+)">/g, '<c t="$2" r="$1">'),
  'rows without r': (x) => x.replace(/<row r="[1-3]">/g, '<row>'),
  'cells without r': (x) => x.replace(/<c r="[AB]\d" /g, '<c ').replace(/<c r="[AB]\d">/g, '<c>'),
  '<sheetData /> with a space': (x) => x.replace(/<sheetData>[\s\S]*<\/sheetData>/, '<sheetData />'),
}

type Edit = [string, (o: Opened) => Promise<unknown>]
const EDITS: Edit[] = [
  ['A4 = NEW', (o) => o.set(0, 'A4', 'NEW')],
  ['B6 = NEW', (o) => o.set(0, 'B6', 'NEW')],
  ['B2 = NEW', (o) => o.set(0, 'B2', 'NEW')],
  ['B1 cleared', (o) => o.set(0, 'B1', '')],
  ['A2 cleared', (o) => o.set(0, 'A2', '')],
  ['C3 = 7', (o) => o.set(0, 'C3', '7')],
  ['a row inserted', (o) => o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 1, n: 1 }])],
]

describe('a sheet not written as Excel writes it is saved whole (#608)', () => {
  for (const [name, variant] of Object.entries(VARIANTS)) {
    test(name, async () => {
      const src = await rewritten(await plainBook(), SHEET, variant)
      for (const [edit, run] of EDITS) {
        const o = await openBook(src)
        await run(o)
        const shown = await grid(o)
        const saved = await o.save()
        const again = await openBook(saved.blob)
        expect({ edit, ...(await grid(again)) }).toEqual({ edit, ...shown })
      }
    })
  }

  test('variants put together, random edits', async () => {
    let seed = 608
    const random = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    // (the variants of text first: an encoding is put on what they made)
    const text = Object.entries(VARIANTS).filter(([name]) => !name.startsWith('UTF-16') && !name.startsWith('<sheetData'))
    for (let round = 0; round < 60; round++) {
      // (each once: one put on twice may not be XML any more, a comment inside a comment)
      const picked = [...new Set([0, 1, 2].map(() => text[random(text.length)]))]
      const encoded = random(3)
      const src = await rewritten(await plainBook(), SHEET, (x) => {
        const out = picked.reduce((xml, [, v]) => v(xml) as string, x)
        return encoded ? utf16(out, encoded === 2) : out
      })
      const o = await openBook(src)
      // the variants alone lose nothing of what is shown
      expect({ round, ...(await grid(o)) }).toEqual({ round, ...(await grid(await openBook(await plainBook()))) })
      const edits: string[] = []
      for (let i = random(4) + 1; i > 0; i--) {
        const [name, run] = EDITS[random(EDITS.length)]
        edits.push(name)
        await run(o)
      }
      const shown = await grid(o)
      const again = await openBook((await o.save()).blob)
      const what = { picked: picked.map((p) => p[0]), encoded, edits }
      expect({ what, ...(await grid(again)) }).toEqual({ what, ...shown })
    }
  })

  // (names in the relationships of a workbook that another program could write)
  for (const [name, extra, stays] of [
    ['an element in no namespace', '<note/>', '<note xmlns=""'],
    ['the default namespace taken away', '<x xmlns=""/>', '<x xmlns=""'],
    ['a relationship without the prefix', '<Relationship Id="rId99" Type="urn:t" Target="t"/>', '<Relationship Id="rId99" Type="urn:t" Target="t" xmlns=""'],
  ] as const)
    test(`relationships under a prefix, with ${name}: the file opens and is saved`, async () => {
      const PATH = 'xl/_rels/workbook.xml.rels'
      const src = await rewritten(await plainBook(), PATH, (x) =>
        x.replace(/<(\/?)(Relationships|Relationship)\b/g, '<$1pr:$2').replace('xmlns=', 'xmlns:pr=').replace('</pr:Relationships>', `${extra}</pr:Relationships>`),
      )
      const o = await openBook(src)
      await o.set(0, 'A4', 'NEW')
      // (a part is written again for a new relationship: a comment makes one)
      await o.engine.call('comments.set', ['c1', { id: 'c1', author: { name: 'A' }, text: 'note', time: '2026-01-01T00:00:00Z' }])
      await o.engine.call('xlsx.sheetOp', [0, { op: 'comment', r: 0, c: 0, id: 'c1' }]).catch(() => {})
      const saved = await o.save()
      expect(await (await openBook(saved.blob)).shown(0, 3, 0)).toBe('NEW')
      expect(plainXml((await saved.text(PATH)))).toContain(stays)
    })

  test('a sheet whose end of data is not found fails the save, with a message', async () => {
    const src = await rewritten(await plainBook(), SHEET, (x) => x.replace('</sheetData></worksheet>', ''))
    const o = await openBook(src)
    await o.set(0, 'A4', 'NEW')
    await expect(o.save().then((s) => s.text(SHEET))).rejects.toThrow('could not be written')
  })

  test('saving without an edit keeps every byte of a part that is not in the form', async () => {
    const src = await rewritten(await plainBook(), SHEET, VARIANTS['single quotes'])
    const o = await openBook(src)
    const saved = await o.save()
    const zip = await ZipArchive.open(new BlobSource(src))
    expect(await saved.text(SHEET)).toBe(await zip.text(SHEET))
  })
})

/** the part as it comes out when its bytes, or its text, reach the normaliser in two pieces cut at `at` */
async function cutBytes(bytes: Uint8Array, cuts: number[]) {
  const parts = [0, ...cuts].map((from, i) => bytes.slice(from, cuts[i] ?? bytes.length))
  const src = new ReadableStream<Uint8Array>({
    start(c) {
      for (const p of parts) if (p.length) c.enqueue(p)
      c.close()
    },
  })
  return new Uint8Array(await new Response(plainStream(src)).arrayBuffer())
}

describe('plainXml', () => {
  test('a part cut at every place comes out as the whole one does, its characters whole', async () => {
    // (the pad: the encoding is told from the first 200 bytes, so shorter pieces are put together first)
    const pad = ' '.repeat(220)
    const body = `<r>${pad}<t a="😀x😀" b='>😀'>😀😀&amp;😀</t ><!--😀 ]]> 😀--><![CDATA[😀😀<&]😀]]><?p 😀?><𝒳 𝒴="1">😀<e𝒳/></𝒳>]]<!--c-->>]<?p?>]>&#65;😀</r>`
    for (const [name, doc] of [
      ['any part', `<?xml version="1.0"?>${body}`],
      ['WordprocessingML', `<?xml version="1.0"?>${body.replace('<r>', `<r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`)}`],
      ['renamed', `<?xml version="1.0"?>${body.replace('<r>', `<r xmlns:n="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`)}`],
    ]) {
      const whole = plainXml(doc)
      expect(whole).not.toContain('\uFFFD')
      const bytes = new TextEncoder().encode(doc)
      const wholeBytes = new TextEncoder().encode(whole)
      for (let at = 200; at < bytes.length; at++) expect({ name, at, out: await cutBytes(bytes, [at]) }).toEqual({ name, at, out: wholeBytes })
      for (let at = 200; at < bytes.length - 3; at += 7) expect({ name, at, out: await cutBytes(bytes, [at, at + 1, at + 2, at + 3]) }).toEqual({ name, at, out: wholeBytes })
    }
  })

  test('a long CDATA section of astral characters is saved as it was (#608)', async () => {
    let cells = ''
    for (let i = 1; i <= 20000; i++) cells += `<row r="${i}"><c r="A${i}" t="inlineStr"><is><t><![CDATA[${'😀'.repeat(10)}${i % 2 ? '' : 'x'}]]></t></is></c></row>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: cells }] }))
    await o.set(0, 'B1', '1')
    expect((await (await o.save()).text(SHEET)).includes('\uFFFD')).toBe(false)
  })

  test('a tag of many chunks with > in its values is looked at once', () => {
    const time = (mb: number) => {
      const xml = `<a><b v="${'>x'.repeat(mb << 19)}"/></a>`
      const t = performance.now()
      expect(plainXml(xml)).toContain('&gt;x&gt;x')
      return performance.now() - t
    }
    time(1)
    // (eight times the tag: about eight times the time, sixty-four were it looked at again at every chunk)
    expect(time(8) / time(1)).toBeLessThan(24)
  })

  test('leaves the names of a part that differs in Markup Compatibility only (Word 2007)', () => {
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    const xml = `<w:document xmlns:ve="${MC}" xmlns:w="${WML}"><w:body><!-- kept --><w:p w:rsidR='00AB'><w:r><w:t><![CDATA[a<b &#65;]]></w:t></w:r></w:p><?kept ?></w:body></w:document>`
    expect(plainXml(xml)).toBe(xml)
  })

  test('keeps comments and CDATA sections of a WordprocessingML part it renames', () => {
    const xml = `<n:document xmlns:n="${WML}"><!-- <n:p> --><n:t><![CDATA[<n:p>&#65;]]></n:t></n:document>`
    expect(plainXml(xml)).toBe(`<w:document xmlns:w="${WML}"><!-- <n:p> --><w:t><![CDATA[<n:p>&#65;]]></w:t></w:document>`)
  })

  test('never gives a name to a namespace it is not in', () => {
    const xml = `<a:document xmlns:a="${WML}"><a:p xmlns:w="urn:other"><a:r><w:x w:v="1"/></a:r></a:p></a:document>`
    expect(plainXml(xml)).toBe(`<w:document xmlns:w="${WML}"><w:p xmlns:w_1="urn:other"><w:r><w_1:x w_1:v="1"/></w:r></w:p></w:document>`)
    expect(plainXml(`<a:document xmlns:a="${WML}" xmlns:w="urn:other"><w:x/></a:document>`)).toBe(`<w:document xmlns:w="${WML}" xmlns:w_1="urn:other"><w_1:x/></w:document>`)
  })

  test('keeps a comment taken out from between `]]` and `>` from ending a section that is not there', () => {
    for (const [from, to] of [['a]]<!--c-->>b', 'a]]&gt;b'], ['a]<?p ?>]>b', 'a]]&gt;b'], [']<!---->]<!---->>', ']]&gt;'], ['<![CDATA[]]]]>>', ']]&gt;']]) expect(plainXml(`<a>${from}</a>`)).toBe(`<a>${to}</a>`)
  })

  test('renames the name an xsi:type gives', () => {
    const XSI = 'http://www.w3.org/2001/XMLSchema-instance'
    expect(plainXml(`<n:a xmlns:n="${WML}" xmlns:xsi="${XSI}" xsi:type="n:T"/>`)).toBe(`<w:a xmlns:w="${WML}" xmlns:xsi="${XSI}" xsi:type="w:T"/>`)
  })

  test('keeps an element in no namespace where the written default one outlives its prefix', () => {
    const P = 'http://schemas.openxmlformats.org/package/2006/relationships'
    expect(plainXml(`<pr:a xmlns:pr="${P}"><pr:b xmlns:pr="urn:b"><e/></pr:b></pr:a>`)).toContain('<e xmlns=""/>')
  })

  test('declares a prefix once where the default namespace is taken away', () => {
    const P = 'http://schemas.openxmlformats.org/package/2006/relationships'
    const [open] = plainXml(`<pr:a xmlns:pr="${P}" xmlns:w="${P}" xmlns:w_1="${P}" xmlns:q="${WML}"><x xmlns=""/></pr:a>`).match(/<x[^>]*>/)!
    expect(open.match(/xmlns:w_1=/g)).toHaveLength(1)
  })

  test('renamed parts hold the same names and values: random nesting and rebinding', () => {
    const XSI = 'http://www.w3.org/2001/XMLSchema-instance'
    const NS = [WML, REL, 'http://schemas.openxmlformats.org/drawingml/2006/main', 'http://schemas.openxmlformats.org/markup-compatibility/2006', 'http://schemas.openxmlformats.org/package/2006/relationships', 'http://schemas.openxmlformats.org/package/2006/content-types', XSI, 'urn:a', 'urn:b']
    const PREFIXES = ['w', 'r', 'a', 'mc', 'x', 'pr', 'xsi', 'w_1', 'ns_1', 'pr_1', '']
    let seed = 2006
    const random = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const pick = <T>(of: T[]) => of[random(of.length)]
    const element = (bound: Map<string, string>, depth: number): string => {
      const inner = new Map(bound)
      let attrs = ''
      const declared = new Set<string>()
      for (let i = depth ? random(3) : 3; i > 0; i--) {
        const p = pick(PREFIXES)
        if (declared.has(p)) continue
        declared.add(p)
        // (the default namespace may also be taken away)
        const uri = !p && random(3) === 0 ? '' : pick(NS)
        inner.set(p, uri)
        attrs += ` ${p ? `xmlns:${p}` : 'xmlns'}="${uri}"`
      }
      const name = () => {
        const p = pick([...inner.keys()].filter(Boolean).concat(''))
        return p ? `${p}:e${random(3)}` : `e${random(3)}`
      }
      // (no two attributes of one name in one namespace)
      const seen = new Set<string>()
      for (let i = random(3); i > 0; i--) {
        const q = random(2) ? name() : `v${random(3)}`
        const colon = q.indexOf(':')
        const full = colon < 0 ? q : `${inner.get(q.slice(0, colon))} ${q.slice(colon + 1)}`
        if (seen.has(full)) continue
        seen.add(full)
        attrs += ` ${q}="${pick(['1', 'a>b', 'x:y', ''])}"`
      }
      // (a value that is a name: `xsi:type`)
      const xsi = [...inner].find(([p, uri]) => p && uri === XSI)?.[0]
      if (xsi && random(2) && !seen.has(`${XSI} type`)) attrs += ` ${xsi}:type="${name()}"`
      const n = name()
      let content = ''
      if (depth < 4) for (let i = random(3); i > 0; i--) content += element(inner, depth + 1)
      return `<${n}${attrs}>${content}t</${n}>`
    }
    /** the document with every name resolved: what it says, whatever prefixes it says it with */
    const resolved = (xml: string) => {
      const out: unknown[] = []
      const stack: Map<string, string>[] = [new Map()]
      for (const [, close, q, raw] of xml.matchAll(/<(\/)?([^\s/>]+)((?:\s+[^\s=]+="[^"]*")*)\s*>/g)) {
        if (close) {
          stack.pop()
          out.push('/')
          continue
        }
        const scope = new Map(stack[stack.length - 1])
        const attrs = [...raw.matchAll(/\s+([^\s=]+)="([^"]*)"/g)].map((m) => [m[1], m[2].replace(/&gt;/g, '>')])
        for (const [a, v] of attrs) if (a === 'xmlns' || a.startsWith('xmlns:')) scope.set(a.slice(6), v)
        const full = (name: string, attribute: boolean) => {
          const colon = name.indexOf(':')
          const prefix = colon < 0 ? '' : name.slice(0, colon)
          if (colon >= 0 && !scope.has(prefix)) throw new Error(`no namespace for ${name}`)
          return `{${colon < 0 && attribute ? '' : (scope.get(prefix) ?? '')}}${name.slice(colon + 1)}`
        }
        const own = attrs.filter(([a]) => a !== 'xmlns' && !a.startsWith('xmlns:')).map(([a, v]) => [full(a, true), v])
        expect(new Set(own.map((a) => a[0])).size).toBe(own.length)
        const typed = own.map(([a, v]) => [a, a === `{${XSI}}type` ? full(v, false) : v])
        out.push([full(q, false), typed.sort()])
        stack.push(scope)
      }
      return out
    }
    let renamed = 0
    for (let round = 0; round < 4000; round++) {
      const xml = element(new Map(), 0)
      const out = plainXml(xml)
      if (out !== xml) renamed++
      expect({ xml, out, names: resolved(out) }).toEqual({ xml, out, names: resolved(xml) })
    }
    expect(renamed).toBeGreaterThan(1000)
  })

  const office = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n<c r="A1" t="str"><f>"a"&amp;\'b\' > 1</f><v /></c><t xml:space="preserve"> &#13; = \' </t></worksheet>'

  test('leaves a part in the form as it is, in one piece or in many', async () => {
    expect(plainXml(office)).toBe(office)
    for (const size of [1, 7, 201]) {
      const bytes = new TextEncoder().encode(office)
      let at = 0
      const src = new ReadableStream<Uint8Array>({ pull: (c) => (at < bytes.length ? c.enqueue(bytes.slice(at, (at += size))) : c.close()) })
      expect(await new Response(plainStream(src)).text()).toBe(office)
    }
  })

  test('brings every other writing into it, the same however the bytes are cut', async () => {
    const odd = `<?xml version='1.0' encoding='UTF-8'?><a b='1"2' c = "x>y" ><!--<row>--><?p ?><![CDATA[<&>]]>&#65;</a >`
    const out = `<?xml version='1.0' encoding='UTF-8'?><a b="1&quot;2" c="x&gt;y">&lt;&amp;&gt;A</a>`
    expect(plainXml(odd)).toBe(out)
    for (const size of [1, 2, 3, 5, 11, 64]) {
      const bytes = utf16(odd)
      let at = 0
      const src = new ReadableStream<Uint8Array>({ pull: (c) => (at < bytes.length ? c.enqueue(bytes.slice(at, (at += size))) : c.close()) })
      expect(await new Response(plainStream(src)).text()).toBe(out.replace("'UTF-8'", "'UTF-8'"))
    }
  })

  test('gives the namespaces the writers know the prefixes they write', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    expect(plainXml(`<ns0:document xmlns:ns0="${W}"><ns0:body a="1" ns0:val="2"></ns0:body></ns0:document>`)).toBe(`<w:document xmlns:w="${W}"><w:body a="1" w:val="2"></w:body></w:document>`)
    expect(plainXml(`<document xmlns="${W}" xmlns:w="${W}"><body w:val="2"/></document>`)).toBe(`<w:document xmlns:w="${W}"><w:body w:val="2"/></w:document>`)
    const P = 'http://schemas.openxmlformats.org/package/2006/relationships'
    expect(plainXml(`<pr:Relationships xmlns:pr="${P}"><pr:Relationship Id="a"/></pr:Relationships>`)).toBe(`<Relationships xmlns="${P}"><Relationship Id="a"/></Relationships>`)
  })

  test('declareNamespaces adds what no element declares, and nothing else', () => {
    const local = '<w:document xmlns:w="x"><a:graphic xmlns:a="y"><a:b/></a:graphic></w:document>'
    expect(declareNamespaces(local)).toBe(local)
    expect(declareNamespaces('<w:document xmlns:w="x"><w:hyperlink r:id="1"/></w:document>')).toBe(
      '<w:document xmlns:w="x" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:hyperlink r:id="1"/></w:document>',
    )
  })
})

const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

const words = (p: string) => `<${p}body><${p}p><${p}r><${p}t>Hello world</${p}t></${p}r></${p}p><${p}p><${p}r><${p}t>Two</${p}t></${p}r></${p}p></${p}body>`
/** one document, its main namespace under three prefixes, nothing else declared */
const DOCS = {
  'only w declared': `<w:document xmlns:w="${WML}">${words('w:')}</w:document>`,
  'another prefix': `<ns0:document xmlns:ns0="${WML}">${words('ns0:')}</ns0:document>`,
  'the default namespace': `<document xmlns="${WML}">${words('')}</document>`,
}

const docx = (main: string) =>
  writeZip(
    new Map(
      Object.entries({
        '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
        '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
        'word/document.xml': main,
      }),
    ),
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  )

async function openDocx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(src, {})
  await engine.call('docx.start', [])
  const blocks = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as any[])
  return { engine, blocks, text: blocks.map((b) => (b.t === 'p' ? b.runs.map((r: any) => (r.t === 'text' ? r.text + (r.lk ? '@' : '') : r.t)).join('|') : b.t)) }
}

/** prefixes used where nothing declares them (what makes a part one that does not open) */
function undeclared(xml: string): string[] {
  const declared = new Set([...xml.matchAll(/\sxmlns:([\w.-]+)=/g)].map((m) => m[1]))
  return [...new Set([...xml.matchAll(/<\/?([\w.-]+):|\s([\w.-]+):[\w.-]+="/g)].map((m) => m[1] ?? m[2]))].filter((p) => p !== 'xmlns' && p !== 'xml' && !declared.has(p))
}

type DocEdit = (x: Awaited<ReturnType<typeof openDocx>>) => Promise<unknown>
const edit = (x: Awaited<ReturnType<typeof openDocx>>, p: any) => x.engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, edited: true }])] }])
const DOC_EDITS: Record<string, DocEdit> = {
  'a link': async (x) => {
    const p = x.blocks[0]
    const lk = await x.engine.call('docx.link', ['https://example.com/'])
    await edit(x, { ...p, runs: [{ ...p.runs[0], text: 'Hello ' }, { ...p.runs[0], text: 'world', lk }] })
  },
  'a picture': async (x) => {
    const { rid } = (await x.engine.call('docx.image', [PNG.slice().buffer, 'png'])) as { rid: string }
    await edit(x, { ...x.blocks[0], runs: [...x.blocks[0].runs, { t: 'image', rid, w: 20, h: 20, s: {} }] })
  },
  'a header and a page number': (x) => x.engine.call('docx.hf', [{ parts: { footer: [{ text: 'p {PAGE}' }], header: [{ text: 'head' }] } }]),
  'a table': async (x) => {
    const para = (pid: number) => ({ pid, from: x.blocks[0].pid, orig: [], parts: [[{ text: 'cell' }]] })
    await x.engine.call('docx.table', [{ tid: 900, anchor: x.blocks[0].pid, spec: { tid: 900, cols: [100], rows: [{ cells: [{ colSpan: 1, rowSpan: 1, paras: [para(901)] }] }] } }])
  },
  'a list': (x) => edit(x, { ...x.blocks[0], pd: { list: 'bullet' } }),
  'a tracked insertion': (x) => edit(x, { ...x.blocks[0], runs: [...x.blocks[0].runs, { ...x.blocks[0].runs[0], text: ' new', tc: { k: 'ins', a: 'A', d: '2026-01-01T00:00:00Z' } }] }),
  'a comment': async (x) => {
    await x.engine.call('comments.set', ['c1', { id: 'c1', author: { name: 'A' }, text: 'note', time: '2026-01-01T00:00:00Z' }])
    await edit(x, { ...x.blocks[0], runs: [{ ...x.blocks[0].runs[0], cm: ['c1'] }] })
  },
}

describe('a DOCX that declares little, or another prefix, is saved as XML that opens (#599)', () => {
  for (const [name, main] of Object.entries(DOCS)) {
    test(name, async () => {
      const src = await docx(main)
      for (const [what, run] of Object.entries(DOC_EDITS)) {
        const x = await openDocx(src)
        await run(x)
        const saved = (await x.engine.call('save', [])) as Blob
        const zip = await ZipArchive.open(new BlobSource(saved))
        for (const e of zip.list().filter((e) => e.name.endsWith('.xml'))) expect({ what, part: e.name, undeclared: undeclared(await zip.text(e.name)) }).toEqual({ what, part: e.name, undeclared: [] })
        const again = await openDocx(saved)
        const text = JSON.stringify(again.text)
        expect(text).toContain('Two')
        if (what === 'a link') expect(again.text[0]).toBe('Hello |world@')
        if (what === 'a table') expect(again.text).toContain('tbl')
        if (what === 'a tracked insertion') expect(text).toContain('new')
        // nothing is left in a namespace of its own: what is new and what was there are read alike
        expect(await zip.text('word/document.xml')).not.toMatch(/<(ns0:|body|p>|r>|t>)/)
      }
    })
  }
})

describe('a DOCX whose ids are not written as Word writes them keeps its comments (#608)', () => {
  const note = `<w:comments xmlns:w="${WML}"><w:comment w:id="0" w:author="B" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>old note</w:t></w:r></w:p></w:comment></w:comments>`
  const main = `<w:document xmlns:w="${WML}"><w:body><w:p><w:commentRangeStart w:id="0"/><w:r><w:t>noted</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:body></w:document>`
  const forms: Record<string, (x: string) => string> = {
    'single quotes': (x) => x.replace(/="([^"'<>]*)"/g, "='$1'"),
    'blanks around =': (x) => x.replace(/ ([\w:]+)="/g, ' $1 = "'),
    'blanks in closing tags': (x) => x.replace(/<\/([\w:]+)>/g, '</$1 >'),
    'character references': (x) => x.replace(/w:id="0"/g, 'w:id="&#48;"'),
  }
  for (const [name, form] of Object.entries(forms))
    test(name, async () => {
      const src = await writeZip(
        new Map(
          Object.entries({
            '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>',
            '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
            'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/comments" Target="comments.xml"/></Relationships>`,
            'word/document.xml': form(main),
            'word/comments.xml': form(note),
          }),
        ),
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      )
      const x = await openDocx(src)
      await edit(x, { ...x.blocks[1], runs: [{ ...x.blocks[1].runs[0], text: 'changed' }] })
      const again = await openDocx((await x.engine.call('save', [])) as Blob)
      expect(again.text[1]).toBe('changed')
      expect(((await again.engine.call('comments.list', [])) as any[]).map((c) => c.text)).toEqual(['old note'])
    })
})

test('a picture put on a slide that declares no r: is saved with it (#599)', async () => {
  const slide = slideXml(sp(2)).replace(/ xmlns:r="[^"]*"/, '')
  const src = await rewritten(await buildDeck(fullDeck()), 'ppt/slides/slide1.xml', () => slide)
  const engine = new Engine(() => {})
  await engine.open(src, {})
  const rid = await engine.call('pptx.image', [0, PNG.slice().buffer, 'png'])
  await engine.call('pptx.shapes', [0, [{ op: 'insert', kind: 'image', box: { x: 1, y: 1, w: 50, h: 50 }, rid }]])
  const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
  const xml = await zip.text('ppt/slides/slide1.xml')
  expect(xml).toContain('r:embed=')
  expect(undeclared(xml)).toEqual([])
})
