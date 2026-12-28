/** A sheet of numbers in narrow columns, and fonts as wide as Calibri's, for the unit and the browser tests of how numbers fit. */
import { testFont } from './font-builder'
import { book, rows } from './xlsx-builder'

/** what Calibri's characters of numbers are wide, in thousandths of its size */
const CALIBRI = { ...Object.fromEntries([...'0123456789'].map((d) => [d, 507])), ',': 250, '.': 252, '-': 306, '+': 498, '/': 386, '#': 498, E: 488 }

/** a font with these widths; `wider`: as many times as wide, as the font that stands in for a missing one may be */
export const calibri = (wider = 1) => testFont({ family: 'Calibri', advance: Math.round(500 * wider), space: Math.round(226 * wider), own: Object.fromEntries(Object.entries(CALIBRI).map(([ch, w]) => [ch, Math.round(w * wider)])) })

const FORMATS = [0, 3, 1, 4, 2, 164]
const styles =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="0.000"/><numFmt numFmtId="165" formatCode="dd/mm/yyyy"/></numFmts>' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs>' +
  FORMATS.map((n) => `<xf numFmtId="${n}" applyNumberFormat="1"/>`).join('') +
  '<xf numFmtId="165" applyNumberFormat="1"><alignment textRotation="90"/></xf><xf numFmtId="3" applyNumberFormat="1"><alignment shrinkToFit="1"/></xf><xf numFmtId="165" applyNumberFormat="1"/><xf numFmtId="0"><alignment shrinkToFit="1"/></xf>' +
  '<xf numFmtId="165" applyNumberFormat="1"><alignment textRotation="45"/></xf><xf numFmtId="165" applyNumberFormat="1"><alignment horizontal="left" textRotation="45"/></xf>' +
  '<xf numFmtId="3" applyNumberFormat="1"><alignment textRotation="45"/></xf><xf numFmtId="3" applyNumberFormat="1"><alignment horizontal="center" textRotation="-45"/></xf>' +
  '</cellXfs></styleSheet>'
const [GENERAL, THOUSANDS, WHOLE, MONEY, TWO, THREE, TURNED, SHRUNK, DATE, SHRUNK_GENERAL, TILTED, TILTED_OUT, UP, DOWN] = FORMATS.map((_, i) => i).concat(6, 7, 8, 9, 10, 11, 12, 13)

/** by column: A of the default width (64 px), B 4.7 characters wide, C 4 */
export const NUMBERS: { at: string; v: number; s: number; shown: string }[] = [
  // whole numbers the width was made for (#649)
  { at: 'A1', v: 12345678, s: GENERAL, shown: '12345678' },
  { at: 'A2', v: 1800000, s: THOUSANDS, shown: '1,800,000' },
  { at: 'A3', v: 4572000, s: THOUSANDS, shown: '4,572,000' },
  { at: 'A4', v: 12345678, s: WHOLE, shown: '12345678' },
  { at: 'A5', v: 12345.67, s: MONEY, shown: '12,345.67' },
  { at: 'A6', v: 1234567, s: GENERAL, shown: '1234567' },
  // only a General number may be shown with fewer digits (#732)
  { at: 'B1', v: 12.3456, s: THREE, shown: '###' },
  { at: 'B2', v: 12.5, s: TWO, shown: '###' },
  { at: 'B3', v: 1234.5, s: MONEY, shown: '###' },
  { at: 'B4', v: 12.3456, s: GENERAL, shown: '12.3' },
  { at: 'B5', v: 12345678, s: WHOLE, shown: '###' },
  // turned it has the height of its row, shrunk it is shown whole (#653)
  { at: 'C7', v: 46357, s: TURNED, shown: '01/12/2026' },
  { at: 'C8', v: 1234567, s: SHRUNK, shown: '1,234,567' },
  { at: 'C9', v: 46357, s: DATE, shown: '###' },
  { at: 'C10', v: 1234567.891, s: SHRUNK_GENERAL, shown: '1234567.891' },
  // tilted it is held by the width too, unless it starts at the left: then it goes out over the cells beside it
  { at: 'C11', v: 46357, s: TILTED, shown: '##' },
  { at: 'C12', v: 46357, s: TILTED_OUT, shown: '01/12/2026' },
]

/** in rows 11 and 12 of column E (64 px): tilted, and whole in their cells */
export const TILTED_WHOLE = ['7,654,321', '8,765,432']

const TITLE = 'A long title that is merged over six columns of the sheet and is much wider than column D'

export const numberBook = () => {
  const grid = Array.from({ length: 12 }, (_, r) => ['A', 'B', 'C'].map((c) => NUMBERS.find((n) => n.at === c + (r + 1)) ?? null).map((n) => n && { s: n.s, v: n.v }))
  const tail = [{ s: 0, v: TITLE }, { s: 0, v: 'Region' }, { s: 0, v: 'North' }]
  const tilted: Record<number, { s: number; v: number }> = { 10: { s: UP, v: 7654321 }, 11: { s: DOWN, v: 8765432 } }
  return book({
    sheets: [
      {
        name: 'Numbers',
        head: '<cols><col min="2" max="2" width="4.7" customWidth="1"/><col min="3" max="3" width="4" customWidth="1"/></cols>',
        rows: rows(grid.map((cells, r) => [...cells, tail[r] ?? null, tilted[r] ?? null])).replace('<row r="7">', '<row r="7" ht="70" customHeight="1">'),
        tail: '<mergeCells count="1"><mergeCell ref="D1:I1"/></mergeCells>',
      },
    ],
    styles,
  })
}
