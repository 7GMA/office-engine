/** Footnotes and endnotes with a mark of their own (`*`, `†`) in place of a number (#314). */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opDeleteForward, opInsert } from '../src/react/edit/input'
import { docxToHtml, docxToMarkdown, docxToText } from '../src/react/file/text'
import { bareDocx } from './docx-builder'
import { closeAll, type Doc, open, zipOf } from './odt-check'
import { odtFile } from './odt-builder'

afterEach(closeAll)

const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const ref = (id: number, own = '', on = '1', kind = 'footnote') =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference${own ? ` w:customMarkFollows="${on}"` : ''} w:id="${id}"/>${own ? `<w:t>${own}</w:t>` : ''}</w:r>`
const docx = async (...paras: string[]) => open(await bareDocx(paras.map((p) => `<w:p>${p}</w:p>`).join('')), {}, 'test.docx')
const shown = (d: Doc, i = 0) => (d.st.blocks[i] as Paragraph).runs.map((r) => ('text' in r ? r.text : '')).join('')
const documentXml = async (b: Blob) => (await zipOf(b)).text('word/document.xml')

describe('a note with a mark of its own', () => {
  test('DOCX: the mark alone is shown, and the numbers go on without it', async () => {
    const d = await docx(
      t('A') + ref(1) + t(' B') + ref(2, '†') + t(' C') + ref(3) + t(' D') + ref(4, 'x', '0') + t(' E') + ref(5, '*', 'true'),
      t('F') + ref(1, '‡', '1', 'endnote') + t(' G') + ref(2, '', '', 'endnote'),
    )
    expect(shown(d)).toBe('A1 B† C2 D3x E*')
    expect(shown(d, 1)).toBe('F‡ Gi')
    expect(docxToText(d.st.blocks)).toContain('A1 B† C2 D3x E*')
    expect(docxToMarkdown(d.st.blocks)).toContain('A1 B† C2 D3x E\\*')
    expect(docxToHtml(d.st.blocks)).toContain('B<sup>†</sup> C<sup>2</sup>')
  })

  test('a mark in a run of its own, and text that goes on in the run of the mark', async () => {
    const d = await docx(t('One') + '<w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/></w:r>' + t('*') + ref(2), t('Two') + ref(3, '* and more') + ref(4))
    expect(shown(d)).toBe('One*1')
    expect(shown(d, 1)).toBe('Two* and more2')
  })

  test('the paragraph edited, undone and redone: the note keeps its mark, in the view and in the saved file', async () => {
    const d = await docx(t('One') + ref(1, '†') + t(' two') + ref(2) + t(' three'))
    opInsert(d.ed, d.select('One', 3), '!')
    await d.settle()
    expect(shown(d)).toBe('One!† two1 three')
    d.ed.undo()
    await d.settle()
    expect(shown(d)).toBe('One† two1 three')
    d.ed.redo()
    await d.settle()
    const blob = await d.client.call('save')
    expect(await documentXml(blob)).toMatch(/<w:footnoteReference w:customMarkFollows="1" w:id="1"\/>(<\/w:r><w:r>(<w:rPr>.*?<\/w:rPr>)?)?<w:t[^>]*>†/)
    const again = await open(blob, {}, 'again.docx')
    expect(shown(again)).toBe('One!† two1 three')
  })

  test('the places in the text are what they were: an edit an older release sent lands where it was made', async () => {
    const d = await docx(t('One') + ref(1, '**') + t(' two') + ref(2))
    // (the reference is one place, each letter of its mark another)
    const runs = (d.st.blocks[0] as Paragraph).runs
    expect(runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['One', 'ref', '**', ' two', 'ref'])
    opBackspace(d.ed, d.select('One', 6))
    await d.settle()
    expect(shown(d)).toBe('One* two1')
    // the reference taken out: the note goes, the numbers stay
    opDelete(d.ed, d.select('One', 3, 5))
    await d.settle()
    expect(shown(d)).toBe('One two1')
    expect(await documentXml(await d.client.call('save'))).not.toContain('customMarkFollows')
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect(shown(d)).toBe('One** two1')
  })

  test('the note goes with the last of its mark, and what is typed before the mark stands before the note', async () => {
    const step = async (own: string, edit: (d: Doc) => void, tracking = false) => {
      const d = await docx(t('One') + ref(1, own) + t(' two') + ref(2))
      d.ed.setTracking(tracking)
      edit(d)
      await d.settle()
      const xml = await documentXml(await d.client.call('save'))
      return [shown(d), xml.includes('customMarkFollows')]
    }
    // Backspace after it, Delete before it, the mark selected alone
    expect(await step('†', (d) => opBackspace(d.ed, d.select('One', 5)))).toEqual(['One two1', false])
    expect(await step('†', (d) => opDeleteForward(d.ed, d.select('One', 3)))).toEqual(['One two1', false])
    expect(await step('†', (d) => opDelete(d.ed, d.select('One', 4, 5)))).toEqual(['One two1', false])
    // a letter of two: the note stays
    expect(await step('**', (d) => opBackspace(d.ed, d.select('One', 6)))).toEqual(['One* two1', true])
    expect(await step('**', (d) => opDeleteForward(d.ed, d.select('One', 3)))).toEqual(['One* two1', true])
    // between the two, which look like one place: before both
    expect(await step('†', (d) => opBackspace(d.ed, d.select('One', 4)))).toEqual(['On† two1', true])
    expect(await step('†', (d) => opInsert(d.ed, d.select('One', 4), '!'))).toEqual(['One!† two1', true])
    const d = await docx(t('One') + ref(1, '†'))
    opInsert(d.ed, d.select('One', 4), '!')
    await d.settle()
    expect((d.st.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['One!', 'ref', '†'])
    // a suggestion: the mark is struck out, the note is there until it is accepted
    expect(await step('†', (d) => opBackspace(d.ed, d.select('One', 5)), true)).toEqual(['One† two1', true])
    expect(await step('†', (d) => opDeleteForward(d.ed, d.select('One', 3)), true)).toEqual(['One† two1', true])
  })

  test('ODT: the mark alone, in the text and in the note', async () => {
    const note = (cit: string, text: string, kind = 'footnote') => `<text:note text:note-class="${kind}">${cit}<text:note-body><text:p>${text}</text:p></text:note-body></text:note>`
    const own = (m: string) => `<text:note-citation text:label="${m}">${m}</text:note-citation>`
    const auto = '<text:note-citation>1</text:note-citation>'
    const file = await odtFile({ auto: '', body: `<text:p>A${note(own('&amp;'), 'Marked.')} B${note(auto, 'Counted.')} C${note(own('†'), 'At the end.', 'endnote')}</text:p>` })
    const d = await open(file, {})
    expect(shown(d)).toBe('A& B1 C†')
    const zip = await zipOf(await d.client.call('save'))
    const foot = await zip.text('word/footnotes.xml')
    expect(foot.match(/<w:footnoteRef\/>/g)?.length).toBe(1)
    expect(foot).toMatch(/<w:t>&amp;<\/w:t><\/w:r>.*Marked\./)
    expect(await zip.text('word/endnotes.xml')).toMatch(/<w:t>†<\/w:t><\/w:r>.*At the end\./)
  })

  test('ODT saved as .odt after an edit next to it: the note as the file had it', async () => {
    const note = '<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation text:label="†">†</text:note-citation><text:note-body><text:p>Marked.</text:p></text:note-body></text:note>'
    const d = await open(await odtFile({ auto: '', body: `<text:p>One${note} two</text:p>` }))
    opInsert(d.ed, d.select('One', 3), '!')
    const { content } = await d.save()
    expect(content).toContain(`One!${note} two`)
    // (text like the mark, typed after it, is text)
    opInsert(d.ed, d.select('One', 6), '†')
    expect((await d.save()).content).toMatch(/<\/text:note>(<text:span[^>]*>)?†(<\/text:span>)? two/)
  })
})
