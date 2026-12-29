/**
 * The form a delimited text file (CSV, TSV) is written in: its separator, decimal mark, quotes, line breaks and
 * encoding. `FormReader` notes it while a file is read; a download of that sheet is written in it again.
 */
import { inQuotes, needsQuotes } from '../convert'
import type { ShownSigns } from './numfmt'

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

/** numbers told apart by the mark they were written with, at most (see `FormReader.mark`) */
const MARKED_MAX = 50_000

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
  /** the numbers written with a comma, and with a point (of a file where both are read as numbers) */
  private marks = { ',': new Set<number>(), '.': new Set<number>() }
  private count = { ',': 0, '.': 0 }

  constructor(
    readonly sep: string,
    private readonly encoding: string,
    private readonly bom: boolean,
  ) {}

  field(kind: 'texts' | 'numbers' | 'blanks', quoted: boolean, text: string): void {
    this[kind][quoted ? 'quoted' : 'bare']++
    if (quoted && kind === 'texts' && !this.wanton && !needsQuotes(text, this.sep)) this.wanton = true
  }

  /** a number of a file with semicolons, where both `12,5` and `12.5` are read as one */
  number(value: number, text: string): void {
    const mark = text.includes(',') ? ',' : text.includes('.') ? '.' : undefined
    if (!mark) return
    this.count[mark]++
    if (this.marks[mark].size < MARKED_MAX) this.marks[mark].add(value)
  }

  /** the form, as far as the file was read */
  dialect(): TextDialect {
    const { texts, numbers, blanks, wanton } = this
    const all = wanton && !texts.bare && !numbers.bare
    return {
      sep: this.sep,
      decimal: this.sep === ';' && this.count[','] >= this.count['.'] ? ',' : '.',
      quotes: all ? 'all' : wanton && !texts.bare ? 'texts' : 'needed',
      ...(all && blanks.quoted && !blanks.bare ? { quotedBlanks: true } : {}),
      eol: this.eol ?? PLAIN.eol,
      ...(this.open ? { open: true } : {}),
      encoding: this.encoding,
      // (UTF-16 is not told from other text without it)
      bom: this.bom || this.encoding.startsWith('utf-16'),
      ...(this.ascii && !this.bom && this.encoding === 'utf-8' ? { ascii: true } : {}),
    }
  }

  /**
   * The decimal mark `value` is written with: that of the file, but the other one for a number the file has with it
   * only. `1.234` in a file with decimal commas is read as a number a bit over one, and means another one to whoever
   * wrote it: as `1,234` it would be wrong for both.
   */
  mark(value: number, decimal: '.' | ','): '.' | ',' {
    const other = decimal === ',' ? '.' : ','
    return this.marks[other].has(value) && !this.marks[decimal].has(value) ? other : decimal
  }
}

/** a field as it is written; `text`: it is no number and no boolean */
export function writeField(v: string, text: boolean, form: TextDialect): string {
  const quoted = v === '' ? !!form.quotedBlanks : form.quotes === 'all' || (form.quotes === 'texts' && text) || needsQuotes(v, form.sep)
  return quoted ? inQuotes(v) : v
}
