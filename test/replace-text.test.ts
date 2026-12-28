import { describe, expect, test } from 'bun:test'
import { renderDot } from '../src/core/diagram/dot'
import { convertOdfZip } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { book, openBook, rows } from './xlsx-builder'
import { assertPackageClosed } from './package-closed'

/** `$'`, `$&`, `` $` `` and `$$` are patterns in a replacement string, and plain text in a document */
describe('#309 text from a file is put in as it is', () => {
  const NS =
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"'

  test('a link of an .ods to a sheet whose name has a space, its text holding dollars', async () => {
    const cell = `<table:table-cell office:value-type="string"><text:p><text:a xlink:href="#$'My Sheet'.A1">Cost in US$'000 $&amp; $$</text:a></text:p></table:table-cell>`
    const table = (name: string, body: string) => `<table:table table:name="${name}"><table:table-row>${body}</table:table-row></table:table>`
    const files = new Map([
      ['mimetype', 'application/vnd.oasis.opendocument.spreadsheet'],
      ['content.xml', `<office:document-content ${NS}><office:body><office:spreadsheet>${table('Contents', cell)}${table('My Sheet', '<table:table-cell/>')}</office:spreadsheet></office:body></office:document-content>`],
    ])
    const made = await convertOdfZip(await ZipArchive.open(new BlobSource(await writeZip(files))))
    await assertPackageClosed(made!.file)
    const parts = await ZipArchive.open(new BlobSource(made!.file))
    const sheet = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheet).toContain(`location="'My Sheet'!A1"`)
    expect(sheet).toContain('display="$\'My Sheet\'.A1"/></hyperlinks><pageMargins ')
    expect(await parts.text('xl/sharedStrings.xml')).toContain("Cost in US$'000 $&amp; $$")
  })

  test('the name of a node of a graph in its label', () => {
    const { svg } = renderDot(`digraph { "cost $' $&" [label="node \\N"] }`)
    expect(svg).toContain("node cost $' $&amp;")
  })

  test('a sheet written again keeps what its views say', async () => {
    const view = `<extLst><ext uri="{x}"><x:note xmlns:x="urn:example" text="a $' b $&amp; c"/></ext></extLst>`
    const src = await book({ sheets: [{ name: 'S', head: `<sheetViews><sheetView workbookViewId="0">${view}</sheetView></sheetViews>`, rows: rows([[1]]) }] })
    const o = await openBook(src)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'freeze', rows: 1, cols: 0 }])
    const saved = await o.save()
    await assertPackageClosed(saved.blob, src)
    const xml = await saved.text('xl/worksheets/sheet1.xml')
    expect(xml).toContain(view)
    expect(xml).toContain('state="frozen"')
  })
})
