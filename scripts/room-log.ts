// Records room logs with a released build's own editor, for test/collab-old-logs.test.ts to replay with this one:
// what shows differently from the release is what an upgrade would change for a room that has no snapshot of it.
//
//   git worktree add /tmp/release v0.23.1 && ln -s "$PWD/node_modules" /tmp/release/node_modules
//   bun scripts/room-log.ts /tmp/release test/fixtures/rooms
//
// The documents are synthetic. A case is what one does in a room, then what takes it back.
import { bareDocx, para } from '../test/docx-builder'
import { buildDeck, frame, fullDeck, sp, chart } from '../test/pptx-delete-deck'
import { join, loadBuild, openCopy, settle, shown, snapshotAt, replay, toBase64, type Build, type Copy, type Format, type RoomFixture } from '../test/room-log'
import { book, cell, rows } from '../test/xlsx-builder'
import { opEnter, opInsert } from '../src/react/edit/input'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'

type Step = (c: Copy) => unknown
/** `steps`: what is done; `back`: what takes it back; `old`: with the release's own snapshot (it is a whole file) */
type Case = { name: string; steps: Step[]; back: Step[]; old?: boolean }

// ---------------------------------------------------------------- xlsx

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'

/** a list with a filter that hides rows, rules, a link and an array formula; a second sheet with a table */
function workbook() {
  const items = [['ant', 'a', 5], ['bee', 'b', 3], ['cat', 'a', 9], ['dog', 'b', 1], ['eel', 'a', 4], ['fox', 'b', 8]]
  const list =
    rows([['name', 'kind', 'qty'], ...items]).replace(/<row r="(3|5|7)">/g, '<row r="$1" hidden="1">') +
    `<row r="12"><c r="C12"><f t="array" ref="C12:C14">C2:C4*2</f><v>10</v></c></row><row r="13">${cell('C13', 6)}</row><row r="14">${cell('C14', 18)}</row>`
  const tail =
    '<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="a"/></filters></filterColumn></autoFilter>' +
    '<dataValidations count="1"><dataValidation type="list" sqref="B2:B4"><formula1>"a,b,c"</formula1></dataValidation></dataValidations>' +
    '<hyperlinks><hyperlink ref="A2" r:id="rId1"/></hyperlinks>'
  return book({
    sheets: [
      { name: 'List', rows: list, tail },
      { name: 'Tab', rows: rows([['item', 'n', 'm'], ['p', 3, 1], ['q', 1, 2]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
    ],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
      'xl/worksheets/_rels/sheet2.xml.rels': `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${M}" id="1" name="Items" displayName="Items" ref="A1:C3"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="item"/><tableColumn id="2" name="n"/><tableColumn id="3" name="m"/></tableColumns></table>`,
    },
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
  })
}

const range = (r0: number, c0: number, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 })
const set = (sheet: number, ...cells: [number, number, string][]) => (c: Copy) => c.client.call('xlsx.set', sheet, cells.map(([r, col, input]) => ({ r, c: col, input })))
const bold = (c: Copy) => c.client.call('xlsx.format', 0, range(1, 0, 6, 2), { b: true })
const paste = async (c: Copy) => {
  const clip = await c.client.call('xlsx.copy', 1, range(1, 0, 2, 2))
  await c.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range(1, 0, 2, 2), cells: clip.cells, from: { sheet: c.client.info.xlsx!.sheets[1].path, r0: 1, c0: 0 } })
}
const undo = (c: Copy) => c.client.call('xlsx.undo')

const xlsxCases: Case[] = [
  { name: 'a number typed as a table header', old: true, steps: [set(1, [0, 2, '2026'])], back: [undo] },
  { name: 'values typed over an array formula', steps: [set(0, [11, 2, '1'], [12, 2, '2'], [13, 2, '3'])], back: [undo] },
  { name: 'a paste over rows a filter hides', steps: [paste], back: [undo] },
  { name: 'a format over rows a filter hides', steps: [bold], back: [undo] },
  { name: 'a sort of rows with rules and a link', steps: [(c) => c.client.call('xlsx.sheetOp', 0, { op: 'sort', range: range(1, 0, 6, 2), col: 2 })], back: [undo] },
  { name: 'a clear over rows a filter hides', old: true, steps: [(c) => c.client.call('xlsx.sheetOp', 0, { op: 'clear', range: range(1, 0, 6, 2) })], back: [] },
]

// ---------------------------------------------------------------- pptx

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const MATH = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
/** a shape whose line comes from the theme: `p:style`, no `a:ln` */
const themed = `<p:sp><p:nvSpPr><p:cNvPr id="30" name="themed"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4000000" y="400000"/><a:ext cx="900000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>themed</a:t></a:r></a:p></p:txBody></p:sp>`
/** a shape with an equation, as PowerPoint writes it */
const equation = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:a14="${A14}" Requires="a14"><p:sp><p:nvSpPr><p:cNvPr id="31" name="equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="5000000" y="3000000"/><a:ext cx="900000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMathPara xmlns:m="${MATH}"><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara></a14:m></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="31" name="equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></mc:Fallback></mc:AlternateContent>`

function deck() {
  const all = fullDeck()
  const table = frame(32, 'http://schemas.openxmlformats.org/drawingml/2006/table', '<a:tbl><a:tblGrid><a:gridCol w="450000"/></a:tblGrid><a:tr h="300000"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>a</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl>')
  // a text box, a chart, and the shapes of this file
  return buildDeck({
    els: [[2, sp(2)], [5, chart(5, 'rIdChart1')], [30, themed], [31, equation], [32, table]],
    rels: all.rels.filter((r) => r[0] === 'rIdChart1'),
    parts: Object.fromEntries(Object.entries(all.parts).filter(([name]) => /chart11|[Ww]orkbook11|sheet11/.test(name))),
    types: Object.fromEntries(Object.entries(all.types).filter(([name]) => name.includes('chart11'))),
  })
}

/** an edit of the shape `sid` of the first slide */
const shape = (sid: number, edit: (top: number, box: { x: number; y: number; w: number; h: number }) => object) => async (c: Copy) => {
  const el = (await c.client.call('pptx.slide', 0)).els.find((e) => e.top === sid)!
  await c.client.call('pptx.shapes', 0, [edit(el.top!, el.box) as never])
}
const back = (c: Copy) => c.client.call('pptx.undo', false)

const pptxCases: Case[] = [
  { name: 'the line width of a shape that takes its line from the theme', steps: [shape(30, (top) => ({ op: 'line', top, w: 4 }))], back: [back] },
  { name: 'a chart duplicated', old: true, steps: [shape(5, (top) => ({ op: 'duplicate', top }))], back: [back] },
  { name: 'a chart moved and turned', steps: [shape(5, (top, box) => ({ op: 'xfrm', top, box: { ...box, x: box.x + 40, rot: 45 } }))], back: [back] },
  { name: 'a shape with an equation moved', steps: [shape(31, (top, box) => ({ op: 'xfrm', top, box: { ...box, x: box.x + 40 } }))], back: [back] },
]

// ---------------------------------------------------------------- docx

const document = () => bareDocx(para('first paragraph') + para('second paragraph') + para('third paragraph'))
const caret = (pa: string, o: number) => ({ a: { pa, o }, f: { pa, o } })
const docxBack = (c: Copy) => c.editor!.undo()

const docxCases: Case[] = [
  { name: 'text typed', steps: [(c) => opInsert(c.editor!, caret('1', 6), ' and more')], back: [docxBack] },
  { name: 'a paragraph split', steps: [(c) => opEnter(c.editor!, caret('1', 6))], back: [docxBack] },
  { name: 'a table inserted', old: true, steps: [(c) => ((c.editor!.input.lastSel = caret('1', 6)), c.editor!.insertTable(2, 2))], back: [docxBack] },
]

// ----------------------------------------------------------------

/** the files a presentation or a chart in it was made with name who made them: not for a fixture */
async function anonymous(file: Blob): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const parts = new Map<string, Uint8Array>()
  for (const e of zip.list()) {
    if (e.name.endsWith('/')) continue
    let bytes = await zip.bytes(e.name)
    if (e.name === 'docProps/core.xml') bytes = new TextEncoder().encode(new TextDecoder().decode(bytes).replace(/<(dc:creator|cp:lastModifiedBy)>[^<]*</g, '<$1><'))
    else if (/\.(xlsx|docx)$/.test(e.name)) bytes = new Uint8Array(await (await anonymous(new Blob([bytes as BlobPart]))).arrayBuffer())
    parts.set(e.name, bytes)
  }
  return writeZip(parts, file.type)
}

async function record(t: Build, format: Format, base: Blob, c: Case): Promise<RoomFixture['cases'][number]> {
  const hub = new t.CollabHub()
  const copy = await openCopy(t, format, base)
  join(t, copy, hub, 'Ann')
  await settle([copy])
  for (const step of [...c.steps, ...c.back]) {
    await step(copy)
    await settle([copy])
  }
  if (!copy.collab!.session.rev || copy.errors.length) throw new Error(`${c.name}: not recorded ${copy.errors}`)
  const log = structuredClone(hub.rooms.get('r')!.log)
  const live = await shown(t, copy.client)
  copy.collab!.close()
  copy.client.destroy()
  const replayed = await replay(t, format, base, log)
  if (JSON.stringify(replayed.shown) !== JSON.stringify(live)) throw new Error(`${c.name}: the release replays it as something else than it showed`)
  if (!c.old) return { name: c.name, log, shown: live }
  const { snapshot, file } = await snapshotAt(t, format, base, log, log.length)
  return { name: c.name, log, old: { snapshot, ...(file ? { file: await toBase64(file) } : {}) }, shown: live }
}

const [release, out] = process.argv.slice(2)
if (!release || !out) throw new Error('usage: bun scripts/room-log.ts <checkout of the release> <folder to write>')
const t = await loadBuild(release)
const { version } = (await Bun.file(`${release}/package.json`).json()) as { version: string }
const formats: [Format, () => Promise<Blob>, Case[]][] = [['docx', document, docxCases], ['pptx', deck, pptxCases], ['xlsx', workbook, xlsxCases]]
for (const [format, make, cases] of formats) {
  const base = await anonymous(await make())
  const fixture: RoomFixture = { release: version, format, base: await toBase64(base), cases: [] }
  for (const c of cases) fixture.cases.push(await record(t, format, base, c))
  await Bun.write(`${out}/${format}.json`, `${JSON.stringify(fixture, null, 1)}\n`)
  console.log(`${format}: ${fixture.cases.length} cases`)
}
process.exit(0)
