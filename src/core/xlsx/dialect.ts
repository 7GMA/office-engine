/**
 * The form a delimited text file (CSV, TSV) is written in: its separator, decimal mark, quotes, line breaks and
 * encoding. `FormReader` notes it while a file is read; a download of that sheet is written in it again.
 */
import { inQuotes, needsQuotes } from '../convert'
import type { CellXtra } from './cellxtra'
import type { ShownSigns } from './numfmt'
import { T_NUM } from './workbook'

export interface TextDialect {
  sep: string
  /** the decimal mark of the numbers */
  decimal: '.' | ','
  /** which fields are in quotes: those that need them, every text, or every field */
  quotes: 'needed' | 'texts' | 'all'
  /** a blank field is written as `""` */
  quotedBlanks?: boolean
  eol: string
  /** the last line ends with no line break */
  open?: boolean
  /** as `TextDecoder` names it */
  encoding: string
  bom: boolean
  /** the file had plain ASCII letters only: which encoding it is in, it does not say */
  ascii?: boolean
}

/** the form of a file nobody gave one. The byte order mark: Excel on Windows reads a file without one in the system's code page */
const PLAIN: TextDialect = { sep: ',', decimal: '.', quotes: 'needed', eol: '\r\n', encoding: 'utf-8', bom: true }

/** the form a sheet that was no text file is written in as CSV: semicolons for a reader whose numbers have a decimal comma, as Excel does. Tabs are read with a point only, and written so */
export function plainDialect(format: 'csv' | 'tsv', signs?: ShownSigns): TextDialect {
  if (format === 'tsv') return { ...PLAIN, sep: '\t' }
  return signs?.decimal === ',' ? { ...PLAIN, sep: ';', decimal: ',' } : PLAIN
}

/** a table with this separator, as it was always written */
export const separated = (sep: string): TextDialect => ({ ...PLAIN, sep })

/** the decimal mark of a file is that of most of its first numbers with one: this many */
const FIRST = 10_000

/** What a file shows of its form while its fields are read. */
export class FormReader {
  eol?: string
  open = false
  /** every byte read so far is an ASCII letter */
  ascii = true
  private texts = { quoted: 0, bare: 0 }
  private numbers = { quoted: 0, bare: 0 }
  private blanks = { quoted: 0, bare: 0 }
  /** a text was in quotes that did not need them */
  private wanton = false
  /** the decimal mark of the file, once it is settled */
  private decimal?: '.' | ','
  /** the first numbers written with a comma, and with a point, until then */
  private first: [key: number, value: number, mark: '.' | ','][] = []

  constructor(
    readonly sep: string,
    private readonly encoding: string,
    private readonly bom: boolean,
    /** where a number written with the other mark than the file's says so (`CellXtra.mark`) */
    private readonly xtra: Map<number, CellXtra>,
  ) {
    if (sep !== ';') this.decimal = '.'
  }

  /** for rows that are read from the file again: they say nothing new of its form, only of their own numbers (put in `xtra`) */
  again(xtra: Map<number, CellXtra>): FormReader {
    const form = new FormReader(this.sep, this.encoding, this.bom, xtra)
    form.decimal = this.settle()
    return form
  }

  field(kind: 'texts' | 'numbers' | 'blanks', quoted: boolean, text: string): void {
    this[kind][quoted ? 'quoted' : 'bare']++
    if (quoted && kind === 'texts' && !this.wanton && !needsQuotes(text, this.sep)) this.wanton = true
  }

  /**
   * The number of cell `key` in a file with semicolons, where both `12,5` and `12.5` are read as one. `1.234` among
   * decimal commas is read as a number a bit over one, and means another one to whoever wrote it: as `1,234` it would
   * be wrong for both. So a cell with the other mark than the file's keeps it.
   */
  number(key: number, value: number, text: string): void {
    const mark = text.includes(',') ? ',' : text.includes('.') ? '.' : undefined
    if (!mark) return
    if (this.decimal) this.keep(key, value, mark)
    else if (this.first.push([key, value, mark]) === FIRST) this.settle()
  }

  private keep(key: number, value: number, mark: '.' | ','): void {
    // (a whole number is written without a mark)
    if (mark !== this.decimal && !Number.isInteger(value)) this.xtra.set(key, { t: T_NUM, v: value, mark })
  }

  /** the decimal mark of the file, from the numbers read so far when it was not known yet */
  settle(): '.' | ',' {
    if (!this.decimal) {
      const points = this.first.filter((x) => x[2] === '.').length
      this.decimal = points * 2 > this.first.length ? '.' : ','
      for (const x of this.first) this.keep(...x)
      this.first = []
    }
    return this.decimal
  }

  /** the form, as far as the file was read */
  dialect(): TextDialect {
    const { texts, numbers, blanks, wanton } = this
    const all = wanton && !texts.bare && !numbers.bare
    return {
      sep: this.sep,
      decimal: this.settle(),
      quotes: all ? 'all' : wanton && !texts.bare ? 'texts' : 'needed',
      ...(blanks.quoted && !blanks.bare ? { quotedBlanks: true } : {}),
      eol: this.eol ?? PLAIN.eol,
      ...(this.open ? { open: true } : {}),
      encoding: this.encoding,
      // (UTF-16 is not told from other text without it)
      bom: this.bom || this.encoding.startsWith('utf-16'),
      ...(this.ascii && !this.bom && this.encoding === 'utf-8' ? { ascii: true } : {}),
    }
  }
}

/** a field as it is written; `text`: it is no number and no boolean */
export function writeField(v: string, text: boolean, form: TextDialect): string {
  const quoted = v === '' ? !!form.quotedBlanks : form.quotes === 'all' || (form.quotes === 'texts' && text) || needsQuotes(v, form.sep)
  return quoted ? inQuotes(v) : v
}
