/** On/off elements of a Word file that say "off" (#664): `<w:x w:val="0"/>` is the same as no element */
import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { Block, DocxMeta, Paragraph } from '../src/core/docx/types'
import { bareDocx, para, table, wordPart, type DocxParts } from './docx-builder'

const OFF = [' w:val="0"', ' w:val="false"', ' w:val="off"']
const ON = ['', ' w:val="1"', ' w:val="true"', ' w:val="on"']

async function open(body: string, parts: DocxParts = {}) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(await bareDocx(body, parts), {})
  await engine.call('docx.start', [])
  const blocks = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[])
  return { blocks, meta: events.filter((e) => e.event === 'docx:meta').at(-1)!.data as DocxMeta }
}

describe('on/off elements read with their value (#664)', () => {
  test('w:tblHeader: a header row only when it is on', async () => {
    const vals = [...ON, ...OFF]
    const { blocks } = await open(table(vals.map((_, i) => [`r${i}`]), { trPr: (r) => `<w:tblHeader${vals[r]}/>` }))
    const t = blocks.find((b) => b.t === 'tbl')!
    expect(t.rows.map((r) => !!r.header)).toEqual(vals.map((v) => ON.includes(v)))
  })

  test('w:isLgl: the numbers of the levels above are plain only when it is on', async () => {
    const mark = async (val: string | undefined) => {
      const lvl = (i: number, fmt: string, text: string, more = '') => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/>${more}<w:lvlText w:val="${text}"/></w:lvl>`
      const { blocks } = await open(para('a', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + para('b', '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>'), {
        files: { 'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0">${lvl(0, 'upperRoman', '%1.')}${lvl(1, 'decimal', '%1.%2', val === undefined ? '' : `<w:isLgl${val}/>`)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`) },
        rels: '<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
        types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
      })
      return (blocks[1] as Paragraph).marker?.text
    }
    for (const v of ON) expect(await mark(v)).toBe('1.1')
    for (const v of [undefined, ...OFF]) expect(await mark(v)).toBe('I.1')
  })

  test('w:qFormat, w:semiHidden, w:hidden: a style is in the style list by their values', async () => {
    const style = (id: string, more: string) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${more}</w:style>`
    const { meta } = await open(para('x'), {
      styles:
        style('Quick', '<w:qFormat/>') +
        style('NotQuick', '<w:qFormat w:val="0"/>') +
        style('Shown', '<w:semiHidden w:val="0"/><w:qFormat/>') +
        style('Shown2', '<w:hidden w:val="false"/><w:qFormat w:val="1"/>') +
        style('Away', '<w:semiHidden/><w:qFormat/>') +
        style('Away2', '<w:hidden w:val="on"/><w:qFormat/>'),
    })
    expect(meta.styles?.map((s) => s.id)).toEqual(['Normal', 'Quick', 'Shown', 'Shown2'])
  })

  test('w:titlePg: the first page is another one only when it is on, in the last section and in one before it', async () => {
    const page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
    for (const [vals, on] of [[ON, true], [OFF, false]] as const)
      for (const v of vals) {
        expect(!!(await open(para('x'), { sectPr: `${page}<w:titlePg${v}/>` })).meta.titlePg).toBe(on)
        // (the document ends with a section break: the editor changes the section it ends)
        expect(!!(await open(para('x') + para('', `<w:sectPr>${page}<w:titlePg${v}/></w:sectPr>`), { sectPr: page })).meta.titlePg).toBe(on)
      }
  })
})
