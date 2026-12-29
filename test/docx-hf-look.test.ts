/**
 * What the header / footer dialog did not change stays as the file has it (#184): a line that is the same byte for byte,
 * the look and the fields of a changed one, and what the dialog does not show.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { HFLine, HFSetResult } from '../src/core/docx/types'
import { lineEdits, pairLines } from '../src/core/docx/hf-lines'
import { ZipArchive } from '../src/core/zip'
import { partOf } from '../src/react/docx/HeaderFooterDialog'
import { problems } from './docx-valid'
import { clients, commentParts, field, fld, instr, open, p, rangeEnd, rangeStart, run, sdt } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
const part = (body: string) => `<w:hdr ${NS}>${body}</w:hdr>`

/** a document with the header `body` */
async function header(body: string, comments = 0) {
  const cm = comments ? commentParts(comments) : { files: {}, rels: '', types: '' }
  const d = await open(p(run('body')), {
    sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
    files: { ...cm.files, 'word/header1.xml': part(body) },
    rels: cm.rels + '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    types: cm.types + '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  })
  const saved = async () => {
    const xml = await (await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))).text('word/header1.xml')
    return xml.slice(xml.indexOf('>', xml.indexOf('<w:hdr')) + 1, xml.lastIndexOf('<'))
  }
  const shown = async () => partOf(((await d.client.call('docx.hf', {})) as HFSetResult).headers.header)
  /** Apply with these lines: the part written, without its root */
  const apply = async (lines: string[], look: Omit<HFLine, 'text'> = {}) => {
    const res = (await d.client.call('docx.hf', { parts: { header: lines.map((text) => ({ text, ...look })) } })) as HFSetResult
    return { xml: await saved(), shown: partOf(res.headers.header), undo: res.undo }
  }
  return { d, saved, shown, apply }
}

const styled = (pPr: string, ...inside: string[]) => p(`<w:pPr>${pPr}</w:pPr>`, ...inside)
const BOLD = '<w:b/><w:sz w:val="22"/>'
const RED = '<w:i/><w:color w:val="C00000"/>'
const ACME = styled('<w:jc w:val="center"/>', run('ACME draft', BOLD))
const INTERNAL = styled('<w:jc w:val="right"/>', run('Internal only', RED))
const text = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('')

describe('a change in the header / footer dialog leaves what was not changed (#184)', () => {
  test('a letter typed at the end of the second line is all that changes', async () => {
    const h = await header(ACME + INTERNAL)
    expect(await h.shown()).toMatchObject({ text: 'ACME draft\nInternal only', align: undefined, b: undefined, sz: '11' })
    const got = await h.apply(['ACME draft', 'Internal only!'])
    expect(got.xml).toBe(ACME + INTERNAL.replace('only', 'only!'))
    // taken back: the part as it was
    await h.d.client.call('docx.hf', got.undo)
    expect(await h.saved()).toBe(ACME + INTERNAL)
  })

  test('each property goes on every line, alone', async () => {
    const lines = ['ACME draft', 'Internal only']
    const h = await header(ACME + INTERNAL)
    expect((await h.apply(lines, { align: 'right' })).xml).toBe(ACME.replace('center', 'right') + INTERNAL)
    expect((await h.apply(lines, { align: 'left' })).xml).toBe((ACME + INTERNAL).replace(/<w:pPr><w:jc [^>]*><\/w:pPr>/g, ''))
    const b = await header(ACME + INTERNAL)
    expect((await b.apply(lines, { b: true })).xml).toBe(ACME.replace('<w:b/>', '<w:b/><w:bCs/>') + INTERNAL.replace('<w:i/>', '<w:b/><w:bCs/><w:i/>'))
    expect((await b.apply(lines, { b: false })).xml).toBe(ACME.replace('<w:b/>', '') + INTERNAL)
    const s = await header(ACME + INTERNAL)
    const nine = '<w:sz w:val="18"/><w:szCs w:val="18"/>'
    expect((await s.apply(lines, { sz: 9 })).xml).toBe(ACME.replace('<w:sz w:val="22"/>', nine) + INTERNAL.replace('</w:rPr>', `${nine}</w:rPr>`))
    // (an empty size box: the size of the style)
    expect((await s.apply(lines, { sz: 0 })).xml).toBe(ACME.replace('<w:sz w:val="22"/>', '') + INTERNAL)
  })

  test('what is typed in a line of several looks has the look of its place', async () => {
    const line = styled('<w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs>', run('Acme ', '<w:b/>'), run('Ltd', RED), '<w:r><w:tab/></w:r>', run('page '), field('PAGE \\* roman', run('i', '<w:u w:val="single"/>')))
    const now = async (t: string) => (await (await header(line)).apply([t])).xml
    expect(await now('Acme Big Ltd\tpage {PAGE \\* roman}')).toBe(line.replace('Acme ', 'Acme Big '))
    expect(await now('Acme Limited\tpage {PAGE \\* roman}')).toBe(line.replace('Ltd', 'Limited'))
    expect(await now('Acme\tpage {PAGE \\* roman}')).toBe(line.replace('Acme ', 'Acme').replace(run('Ltd', RED), ''))
    expect(await now('Acme Ltd\tpage {PAGE \\* roman}.')).toBe(line.replace('</w:p>', `${run('.', '<w:u w:val="single"/>')}</w:p>`))
    expect(await now('Acme Ltd\tpa\tge {PAGE \\* roman}')).toContain(`${run('pa')}<w:r><w:tab/></w:r>${run('ge ')}`)
    expect(await now('Acme {NUMPAGES}Ltd\tpage {PAGE \\* roman}')).toContain('<w:fldSimple w:instr=" NUMPAGES "><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>')
  })

  test('lines split, joined, added, moved and taken out keep their looks', async () => {
    const now = async (...lines: string[]) => (await (await header(ACME + INTERNAL)).apply(lines)).xml
    expect(await now('ACME draft', 'Internal', 'only')).toBe(ACME + INTERNAL.replace(' only', '') + INTERNAL.replace('Internal ', ''))
    expect(await now('ACME draft Internal only')).toBe(ACME.replace('draft', 'draft ').replace('</w:p>', `${run('Internal only', RED)}</w:p>`))
    expect(await now('New', 'ACME draft', 'Internal only')).toBe(ACME.replace('ACME draft', 'New') + ACME + INTERNAL)
    expect(await now('ACME draft', 'Internal only', 'New')).toBe(ACME + INTERNAL + INTERNAL.replace('Internal only', 'New'))
    expect(await now('Internal only', 'ACME draft')).toBe(INTERNAL + ACME)
    expect(await now('Internal only')).toBe(INTERNAL)
    expect(await now('ACME draft')).toBe(ACME)
    expect(await now('Something', 'else')).toBe(ACME.replace('ACME draft', 'Something') + INTERNAL.replace('Internal only', 'else'))
  })

  test('pictures, tables, controls, links, bookmarks and tracked changes stay where they are', async () => {
    const pict = '<w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r>'
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`
    const mark = '<w:bookmarkStart w:id="4" w:name="here"/><w:bookmarkEnd w:id="4"/>'
    const link = `<w:hyperlink r:id="rId9">${run('site', '<w:u w:val="single"/>')}</w:hyperlink>`
    const body =
      p(run('One '), pict, mark, run('two')) + tbl +
      sdt('<w:id w:val="7"/><w:showingPlcHdr/>', p(run('Title'))) +
      p(run('See '), link) +
      p(run('kept'), '<w:del w:id="3" w:author="a"><w:r><w:delText>gone</w:delText></w:r></w:del>', run(' hidden', '<w:vanish/>')) +
      p()
    const h = await header(body)
    expect((await h.shown()).text).toBe('One two\nTitle\nSee site\nkept')
    // (typed behind a link, it is not of the link)
    expect((await h.apply(['One two!', 'Title', 'See site.', 'keep'])).xml).toBe(body.replace('two', 'two!').replace('</w:hyperlink>', `</w:hyperlink>${run('.')}`).replace('kept', 'keep'))
    // the line of a picture taken out leaves the picture; the control goes with its line, the table stays
    const less = await h.apply(['See site', 'keep'])
    expect(less.xml).toStartWith(p(pict, mark) + tbl + p(run('See '), link))
    expect(less.shown.text).toBe('\nSee site\nkeep')
  })

  test('a comment outlives the line it is on; one across lines keeps both ends', async () => {
    const a = p(rangeStart(1), run('first'), rangeEnd(1))
    const b = p(rangeStart(2), run('second'))
    const c = p(run('third'), rangeEnd(2))
    const h = await header(a + b + c, 2)
    const xml = (await h.apply(['third'])).xml
    expect(text(xml)).toBe('third')
    for (const id of [1, 2]) for (const tag of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) expect(xml.split(`<w:${tag} w:id="${id}"/>`)).toHaveLength(2)
  })

  test('a line of a field over several paragraphs keeps its end of the field', async () => {
    const body = p(fld('begin'), instr('IF 1=1'), fld('separate'), run('yes')) + p(run('and'), fld('end')) + p(run('x'))
    const h = await header(body)
    expect((await h.shown()).text).toBe('yes\nand\nx')
    expect((await h.apply(['yes', 'x'])).xml).toBe(body.replace(run('and'), ''))
  })

  test('braces of the text that read as a token stay text until a token is typed there', async () => {
    const body = p(run('{PAGE} of '), field('PAGE', run('1')), run(' {NUMPAGE'))
    const h = await header(body)
    expect((await h.apply(['{PAGE} of {PAGE} {NUMPAGE!'])).xml).toBe(body.replace('NUMPAGE<', 'NUMPAGE!<'))
    const e = await header(body)
    expect((await e.apply(['{PAGE} of {PAGE} {NUMPAGES}'])).xml).toBe(body.replace(' {NUMPAGE', ' ').replace('</w:p>', '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'))
  })

  test('a part of a table alone, an empty one and an emptied one', async () => {
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`
    const mark = styled('<w:jc w:val="right"/><w:rPr><w:i/></w:rPr>')
    expect((await (await header(tbl + mark)).apply(['new'])).xml).toBe(tbl + mark.replace('</w:p>', `${run('new', '<w:i/>')}</w:p>`))
    expect((await (await header('')).apply(['new'])).shown.text).toBe('new')
    expect((await (await header(tbl + ACME)).apply([])).xml).toBe('<w:p/>')
  })

  test('a header of an RTF file, saved as DOCX', async () => {
    const rtf = String.raw`{\rtf1\ansi{\colortbl;\red192\green0\blue0;}{\header\pard\qc\b ACME draft\par\pard\qr\plain\i\cf1 Internal only\par}\pard body\par}`
    const client = await DocumentClient.open(new File([rtf], 'a.rtf'), { worker: false })
    clients.push(client)
    await client.call('docx.start')
    const was = partOf(((await client.call('docx.hf', {})) as HFSetResult).headers.header)
    expect(was.text).toBe('ACME draft\nInternal only')
    const save = async () => new Map([...(await (await ZipArchive.open(new BlobSource((await client.call('save', 'docx')) as Blob))).text('word/header1.xml')).matchAll(/<w:p\b.*?<\/w:p>/gs)].map((m) => [text(m[0]), m[0]]))
    const before = await save()
    await client.call('docx.hf', { parts: { header: [{ text: 'ACME draft' }, { text: 'Internal only!' }] } })
    const after = await save()
    expect(after.get('ACME draft')).toBe(before.get('ACME draft')!)
    expect(after.get('Internal only!')!.replace('only!', 'only')).toBe(before.get('Internal only')!)
  })

  test('random parts, randomly typed over: the text is what was typed, the lines not touched are as they were', async () => {
    let s = 7
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    const pick = <T,>(xs: T[]) => xs[rnd(xs.length)]
    const words = ['Acme', 'draft', 'of', '—', '日本', '😀', '{x}', 'a&amp;b', '']
    const looks = ['', '<w:b/>', RED, '<w:u w:val="single"/>', '<w:vanish/>']
    let id = 10
    const one = (): string => {
      id++
      const r = run(`${pick(words)} ${pick(words)}`, pick(looks))
      return pick([
        () => r, () => r, () => r,
        () => field(pick(['PAGE', 'DATE \\@ "d"', 'IF 1=1']), run('1', pick(looks.slice(0, 3)))),
        () => `<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:noBreakHyphen/><w:t>c</w:t></w:r>`,
        () => `<w:hyperlink w:anchor="x">${r}</w:hyperlink>`,
        () => field('HYPERLINK "https://a.example"', r),
        () => sdt(`<w:id w:val="${id}"/>`, r),
        () => `<w:ins w:id="${id}" w:author="a">${r}</w:ins>`,
        () => `<w:del w:id="${id}" w:author="a"><w:r><w:delText>gone</w:delText></w:r></w:del>`,
        () => `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>${r}<w:bookmarkEnd w:id="${id}"/>`,
        () => '<w:r><w:t>q</w:t><w:pict><v:shape id="s" style="width:9pt;height:9pt"/></w:pict><w:t>r</w:t></w:r>',
      ])()
    }
    const failed: string[] = []
    for (let k = 0; k < 250; k++) {
      const lines = Array.from({ length: 1 + rnd(4) }, () => styled(`<w:jc w:val="${pick(['left', 'center', 'right'])}"/>`, ...Array.from({ length: rnd(5) }, one)))
      const h = await header(lines.join(''))
      const was = (await h.shown()).text.split('\n')
      const now = [...was]
      const at = rnd(now.length)
      for (let e = 1 + rnd(2); e; e--) {
        const t = now[at]
        const [a, b] = [rnd(t.length + 1), rnd(t.length + 1)].sort((x, y) => x - y)
        // (not a half of a character)
        if (/[\uDC00-\uDFFF]/.test((t[a] ?? '') + (t[b] ?? ''))) continue
        now[at] = t.slice(0, a) + pick(['', 'X', ' y ', '\t', '{PAGE}', '{DATE', '-']) + t.slice(rnd(2) ? a : b)
      }
      if (!rnd(4)) now.splice(rnd(now.length + 1), 0, 'new line')
      // (every third time lines are split, joined, moved or taken out: what is left of them is as typed)
      const lineOps = k % 3 === 0
      if (lineOps) {
        const i = rnd(now.length)
        const cut = now[i].search(/ (?!.*[{}])/)
        pick([
          () => cut > 0 && now.splice(i, 1, now[i].slice(0, cut), now[i].slice(cut)),
          () => now.splice(i, 2, now.slice(i, i + 2).join(' ')),
          () => now.push(...now.splice(i, 1)),
          () => now.splice(i, 1),
        ])()
      }
      if (!now.some((l) => l.trim())) now[0] = 'z'
      const got = await h.apply(now)
      // (a line typed over can hold what is a token only now, or take a number: read as text, the words are the same)
      const plain = (t: string) => t.replace(/ #\d+\}/g, '}').split('\n').filter((l) => l.trim() || !lineOps).join('\n').trimEnd()
      const kept = lines.filter((l, i) => !lineOps && i !== at && was[i]?.trim() && !got.xml.includes(l))
      if (plain(got.shown.text) !== plain(now.join('\n')) || kept.length || problems(part(got.xml)).length) failed.push(`${problems(part(got.xml)).join('; ')} ${JSON.stringify(was)} -> ${JSON.stringify(now)}\n  ${JSON.stringify(got.shown.text)}\n  ${lines.join('')}\n  ${got.xml}`)
      for (const c of clients.splice(0)) c.destroy()
    }
    if (failed.length) console.log(`${failed.length} failed\n` + failed.slice(0, 3).join('\n'))
    expect(failed).toHaveLength(0)
  }, 120_000)
})

describe('lines of a dialog compared', () => {
  test('which line is which', () => {
    expect(pairLines(['a b', 'c d'], ['c d!'])).toEqual([1])
    expect(pairLines(['a', 'b'], ['x', 'a', 'b'])).toEqual([-1, 0, 1])
    expect(pairLines(['a', 'b', 'c'], ['a', 'c'])).toEqual([0, 2])
    expect(pairLines(['a'], ['z'])).toEqual([0])
  })

  test('what of a line is another: a word at a time, a character of two units whole', () => {
    expect(lineEdits('one two', 'one two', [], () => false)).toEqual([])
    expect(lineEdits('one two three', 'one 2 three!', [], () => false)).toEqual([{ at: 4, del: 3, ins: '2' }, { at: 13, del: 0, ins: '!' }])
    expect(lineEdits('a😀b', 'a😁b', [], () => false)).toEqual([{ at: 1, del: 2, ins: '😁' }])
    // a long line typed over whole is compared by its ends only
    const long = Array.from({ length: 5000 }, (_, i) => `w${i}`).join(' ')
    expect(lineEdits(`${long} end`, `${long.replace(/w/g, 'v')} end`, [], () => false).length).toBeLessThan(3)
  })
})
