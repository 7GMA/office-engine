/**
 * What Excel's grammar takes of a formula. Our parser reads more than Excel does, and a formula Excel cannot read makes
 * it repair the whole file. One gate on the way in (`asExcel`, then `excelFault`) and one on the way out
 * (`formulaForFile`). The rules are those of ECMA-376 part 1, 18.17, [MS-XLSX] and the documentation of the functions.
 */
import { FUNCTIONS } from './functions'
import { stripFnPrefix, tokenize, type Token } from './lexer'
import { INTERSECT, parseFormula, type Ast } from './parser'
import { colIndex } from './refs'
import { withFunctionPrefixes } from './transform'
import { MAX_COL, MAX_ROW } from './types'

/**
 * The functions of Excel with the fewest and the most arguments each takes ("*": 255, the most of any). Where the
 * documentation leaves a doubt the wider count is taken: a count refused here keeps a formula from being entered.
 */
const ARITY: Record<string, [number, number]> = Object.create(null) as Record<string, [number, number]>
{
  const table =
    '0: FALSE NA NOW PI RAND TODAY TRUE | ' +
    '1: _TRO_ALL _TRO_LEADING _TRO_TRAILING ABS ACOS ACOSH ACOT ACOTH ANCHORARRAY ARABIC AREAS ASC ASIN ASINH ATAN ATANH BAHTTEXT BIN2DEC CHAR CLEAN CODE COLUMNS COS COSH COT COTH COUNTBLANK CSC CSCH CUBESETCOUNT DATESTRING DATEVALUE DAY DBCS DEGREES DETECTLANGUAGE ENCODEURL ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EVEN EXP FACT FACTDOUBLE FISHER FISHERINV FORMULATEXT GAMMA GAMMALN GAMMALN.PRECISE GAUSS HEX2DEC HOUR IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMEXP IMLN IMLOG10 IMLOG2 IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMTAN INFO INT ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISOMITTED ISOWEEKNUM ISREF ISTEXT JIS LEN LENB LN LOG10 LOWER MDETERM MINUTE MINVERSE MONTH MUNIT N NORM.S.INV NORMSDIST NORMSINV NOT OCT2DEC ODD PHI PHONETIC PROPER RADIANS ROWS SEC SECH SECOND SIGN SIN SINGLE SINH SQRT SQRTPI T TAN TANH TIMEVALUE TRANSPOSE TRIM TYPE UNICHAR UNICODE UPPER VALUE WEBSERVICE YEAR | ' +
    '2: ATAN2 BESSELI BESSELJ BESSELK BESSELY BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING CHIDIST CHIINV CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHITEST COMBIN COMBINA CORREL COUNTIF COVAR COVARIANCE.P COVARIANCE.S DAYS DECIMAL DOLLARDE DOLLARFR EDATE EFFECT EOMONTH EXACT F.TEST FIELDVALUE FILTERXML FLOOR FREQUENCY FTEST FVSCHEDULE IFERROR IFNA IMDIV IMPOWER IMSUB INTERCEPT LARGE MMULT MOD MROUND NOMINAL NUMBERSTRING PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERMUT PERMUTATIONA POWER QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT RANDBETWEEN REPT ROUND ROUNDDOWN ROUNDUP RSQ SLOPE SMALL STEYX SUMX2MY2 SUMX2PY2 SUMXMY2 T.DIST.2T T.DIST.RT T.INV T.INV.2T TEXT TINV TRIMMEAN | ' +
    '3: BINOM.INV CHISQ.DIST CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT CRITBINOM CUBEMEMBERPROPERTY DATE DATEDIF DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP EXPON.DIST EXPONDIST F.DIST.RT F.INV F.INV.RT FDIST FINV FORECAST FORECAST.LINEAR GAMMA.INV GAMMAINV LOGINV LOGNORM.INV LOGNORMDIST MAKEARRAY MID MIDB MIRR NEGBINOMDIST NORM.INV NORMINV PDURATION POISSON POISSON.DIST RRI SLN STANDARDIZE T.DIST TBILLEQ TBILLPRICE TBILLYIELD TDIST TIME XNPV | ' +
    '4: BINOM.DIST BINOMDIST F.DIST GAMMA.DIST GAMMADIST HYPGEOMDIST ISPMT LOGNORM.DIST NEGBINOM.DIST NORM.DIST NORMDIST REPLACE REPLACEB SERIESSUM SYD T.TEST TTEST WEIBULL WEIBULL.DIST | ' +
    '6: CUMIPMT CUMPRINC'
  for (const group of table.split(' | ')) {
    const [n, names] = group.split(': ')
    for (const name of names.split(' ')) ARITY[name] = [Number(n), Number(n)]
  }
  const ranges =
    'ACCRINT:6-8 ACCRINTM:4-5 ADDRESS:2-5 AGGREGATE:3-* AMORDEGRC:6-7 AMORLINC:6-7 AND:1-* ARRAYTOTEXT:1-2 AVEDEV:1-* AVERAGE:1-* AVERAGEA:1-* AVERAGEIF:2-3 AVERAGEIFS:3-* BASE:2-3 ' +
    'BETA.DIST:4-6 BETA.INV:3-5 BETADIST:3-5 BETAINV:3-5 BIN2HEX:1-2 BIN2OCT:1-2 BINOM.DIST.RANGE:3-4 CALL:1-* CEILING.MATH:1-3 CEILING.PRECISE:1-2 CELL:1-2 CHOOSE:2-* CHOOSECOLS:2-* CHOOSEROWS:2-* ' +
    'COLUMN:0-1 COMPLEX:2-3 CONCAT:1-* CONCATENATE:1-* COPILOT:1-* COUNT:1-* COUNTA:1-* COUNTIFS:2-* COUPDAYBS:3-4 COUPDAYS:3-4 COUPDAYSNC:3-4 COUPNCD:3-4 COUPNUM:3-4 COUPPCD:3-4 CUBEKPIMEMBER:3-4 CUBEMEMBER:2-3 CUBERANKEDMEMBER:3-4 CUBESET:2-5 CUBEVALUE:1-* ' +
    'DAYS360:2-3 DB:4-5 DDB:4-5 DEC2BIN:1-2 DEC2HEX:1-2 DEC2OCT:1-2 DELTA:1-2 DEVSQ:1-* DISC:4-5 DOLLAR:1-2 DROP:2-3 DURATION:5-6 ECMA.CEILING:1-2 ERF:1-2 EUROCONVERT:3-5 EXPAND:2-4 FILTER:2-3 FIND:2-3 FINDB:2-3 FIXED:1-3 FLOOR.MATH:1-3 FLOOR.PRECISE:1-2 ' +
    'FORECAST.ETS:3-6 FORECAST.ETS.CONFINT:3-7 FORECAST.ETS.SEASONALITY:2-4 FORECAST.ETS.STAT:3-6 FV:3-5 GCD:1-* GEOMEAN:1-* GESTEP:1-2 GETPIVOTDATA:2-254 GROUPBY:3-8 GROWTH:1-4 HARMEAN:1-* HEX2BIN:1-2 HEX2OCT:1-2 HLOOKUP:3-4 HSTACK:1-* HYPERLINK:1-2 HYPGEOM.DIST:5-5 ' +
    'IF:2-3 IFS:2-* IMAGE:1-5 IMPORTCSV:1-* IMPORTTEXT:1-* IMPRODUCT:1-* IMSUM:1-* INDEX:2-4 INDIRECT:1-2 INTRATE:4-5 IPMT:4-6 IRR:1-2 ISO.CEILING:1-2 KURT:1-* LAMBDA:1-* LCM:1-* LEFT:1-2 LEFTB:1-2 LET:3-* LINEST:1-4 LOG:1-2 LOGEST:1-4 LOOKUP:2-3 ' +
    'MAP:2-* MATCH:2-3 MAX:1-* MAXA:1-* MAXIFS:3-* MDURATION:5-6 MEDIAN:1-* MIN:1-* MINA:1-* MINIFS:3-* MODE:1-* MODE.MULT:1-* MODE.SNGL:1-* MULTINOMIAL:1-* NETWORKDAYS:2-3 NETWORKDAYS.INTL:2-4 NORM.S.DIST:2-2 NPER:3-5 NPV:2-* NUMBERVALUE:1-3 ' +
    'OCT2BIN:1-2 OCT2HEX:1-2 ODDFPRICE:8-9 ODDFYIELD:8-9 ODDLPRICE:7-8 ODDLYIELD:7-8 OFFSET:3-5 OR:1-* PERCENTRANK:2-3 PERCENTRANK.EXC:2-3 PERCENTRANK.INC:2-3 PIVOTBY:4-11 PMT:3-5 PPMT:4-6 PRICE:6-7 PRICEDISC:4-5 PRICEMAT:5-6 PROB:3-4 PRODUCT:1-* PV:3-5 ' +
    'QUERYSTRING:1-* RANDARRAY:0-5 RANK:2-3 RANK.AVG:2-3 RANK.EQ:2-3 RATE:3-6 RECEIVED:4-5 REDUCE:2-3 REGEXEXTRACT:2-4 REGEXREPLACE:3-5 REGEXTEST:2-3 REGISTER.ID:2-3 RIGHT:1-2 RIGHTB:1-2 ROMAN:1-2 ROW:0-1 RTD:3-* ' +
    'SCAN:2-3 SEARCH:2-3 SEARCHB:2-3 SEQUENCE:1-4 SHEET:0-1 SHEETS:0-1 SKEW:1-* SKEW.P:1-* SORT:1-4 SORTBY:2-* STDEV:1-* STDEV.P:1-* STDEV.S:1-* STDEVA:1-* STDEVP:1-* STDEVPA:1-* STOCKHISTORY:2-* SUBSTITUTE:3-4 SUBTOTAL:2-* SUM:1-* SUMIF:2-3 SUMIFS:3-* SUMPRODUCT:1-* SUMSQ:1-* SWITCH:3-* ' +
    'TAKE:2-3 TEXTAFTER:2-6 TEXTBEFORE:2-6 TEXTJOIN:3-* TEXTSPLIT:2-6 TOCOL:1-3 TOROW:1-3 TRANSLATE:1-3 TREND:1-4 TRIMRANGE:1-3 TRUNC:1-2 UNIQUE:1-3 VALUETOTEXT:1-2 VAR:1-* VAR.P:1-* VAR.S:1-* VARA:1-* VARP:1-* VARPA:1-* VDB:5-7 VLOOKUP:3-4 VSTACK:1-* ' +
    'WEEKDAY:1-2 WEEKNUM:1-2 WORKDAY:2-3 WORKDAY.INTL:2-4 WRAPCOLS:2-3 WRAPROWS:2-3 XIRR:2-3 XLOOKUP:3-6 XMATCH:2-4 XOR:1-* YEARFRAC:2-3 YIELD:6-7 YIELDDISC:4-5 YIELDMAT:5-6 Z.TEST:2-3 ZTEST:2-3'
  for (const item of ranges.split(' ')) {
    const [name, n] = item.split(':')
    const [min, max] = n.split('-')
    ARITY[name] = [Number(min), max === '*' ? 255 : Number(max)]
  }
}

/** the fewest and most arguments Excel takes for the function (upper case, no prefix); undefined: Excel has no such one */
export const excelArity = (name: string): [number, number] | undefined => ARITY[name]

/** functions whose arguments come in pairs: an odd count (1) or an even one (0) */
const PAIRS: Record<string, number> = { COUNTIFS: 0, SUMIFS: 1, AVERAGEIFS: 1, MAXIFS: 1, MINIFS: 1, LET: 1 }

/** the arguments that have to be cells: Excel takes no value, sum or array there */
const RANGE_ARGS: Record<string, (i: number) => boolean> = {
  SUMIF: (i) => i === 0 || i === 2,
  AVERAGEIF: (i) => i === 0 || i === 2,
  COUNTIF: (i) => i === 0,
  COUNTBLANK: (i) => i === 0,
  COUNTIFS: (i) => i % 2 === 0,
  SUMIFS: (i) => i === 0 || i % 2 === 1,
  AVERAGEIFS: (i) => i === 0 || i % 2 === 1,
  MAXIFS: (i) => i === 0 || i % 2 === 1,
  MINIFS: (i) => i === 0 || i % 2 === 1,
  RANK: (i) => i === 1,
  'RANK.EQ': (i) => i === 1,
  'RANK.AVG': (i) => i === 1,
  SUBTOTAL: (i) => i > 0,
  OFFSET: (i) => i === 0,
  ROW: (i) => i === 0,
  COLUMN: (i) => i === 0,
  AREAS: (i) => i === 0,
}

/** the functions of Excel that may give cells (any that is not Excel's may, too) */
const GIVE_CELLS = new Set('_TRO_ALL _TRO_LEADING _TRO_TRAILING ANCHORARRAY CHOOSE CHOOSECOLS CHOOSEROWS DROP EXPAND IF IFERROR IFNA IFS INDEX INDIRECT LET OFFSET SINGLE SWITCH TAKE TRIMRANGE XLOOKUP'.split(' '))

/**
 * Names Excel takes for commands and functions of the macros of Excel 4: one called bare from a cell is a damaged file
 * (also in a workbook with macros, where another unknown name may be a function of its modules).
 */
const MACRO_NAMES = new Set('ALERT APP.TITLE BEEP BORDER CANCEL.COPY CLEAR CLOSE COLUMN.WIDTH COPY CUT DELETE DIRECTORY ECHO ERROR EVALUATE EXEC EXECUTE FILES FILL.DOWN FONT FOR FORMULA GET.CELL GET.DOCUMENT GET.NAME GET.WORKBOOK GOTO HALT HIDE INITIATE INPUT INSERT MESSAGE MOVE NAMES NEW NEXT NOTE OPEN PASTE PATTERNS POKE PRINT QUIT REFTEXT RENAME REQUEST RESULT RETURN ROW.HEIGHT RUN SAVE SELECT SELECTION SET.NAME SET.VALUE SIZE SORT.BY SPLIT STEP TERMINATE UNDO UNHIDE WHILE WINDOW.SIZE WORKBOOK.SELECT ZOOM'.split(' '))

/** the largest number Excel takes */
const MAX_NUMBER = 9.99999999999999e307

/** what a formula is read with: the workbook's sheets and defined names (lower case), and whether it has macros */
export interface Book {
  sheets?: ReadonlySet<string>
  names?: { has(name: string): boolean }
  macros?: boolean
  /** a formula of another program (ODS): what this editor computes and Excel has not is marked, the rest left */
  foreign?: boolean
}

// ---------------------------------------------------------------- the signs as they are meant

/** signs of running text that stand for one of a formula, and spaces that are none of its own */
const SIGNS: Record<string, string> = {
  '\u2010': '-', '\u2011': '-', '\u2012': '-', '\u2013': '-', '\u2014': '-', '\u2015': '-', '\u2212': '-',
  '\u2265': '>=', '\u2264': '<=', '\u2260': '<>', '\u00d7': '*', '\u00f7': '/',
  '\u00a0': ' ', '\u2000': ' ', '\u2001': ' ', '\u2002': ' ', '\u2003': ' ', '\u2004': ' ', '\u2005': ' ', '\u2006': ' ', '\u2007': ' ', '\u2008': ' ', '\u2009': ' ', '\u200a': ' ', '\u202f': ' ', '\u205f': ' ', '\u3000': ' ',
  '\u200b': '', '\ufeff': '',
}

const RUN = /[\w.$\\\u00a1-\uffff]/
const ERROR_LITERAL = /#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!|SPILL!|CALC!)/iy
/** a sheet name Excel reads without quotes has nothing but these (`quoteSheet` asks more of one it writes) */
const UNQUOTED = /^[\p{L}\p{N}\p{M}_.]*$/u
/** “ ” „: a text of a formula between them */
const OPEN_DOUBLE = '\u201c\u201d\u201e'
const CLOSE_DOUBLE = '\u201d\u201c'

const END = String.raw`(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)`
/** a trimmed reference (`A1:.A10`, `A.:.A`): its sheet, its ends and its colon */
const TRIMMED = new RegExp(String.raw`((?:(?:'(?:''|[^'])*'|[\p{L}\p{N}_.]+)!)?)${END}(\.:\.|\.:|:\.)${END}(?![\p{L}\p{N}_.(!$])`, 'uy')
/** a range that is open at the end of its column (`A2:A`, as Google Sheets writes it) */
const OPEN_END = /(\$?)([A-Za-z]{1,3})(\$?)(\d+):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.(!$[:])/uy
const TRO: Record<string, string> = { '.:.': 'ALL', '.:': 'LEADING', ':.': 'TRAILING' }

const isRun = (ch: string | undefined) => ch !== undefined && RUN.test(ch) && !OPEN_DOUBLE.includes(ch) && ch !== '\u2018' && !(ch in SIGNS)

/** past the text in quotes `q` that starts at `i` (doubled quotes are one in it); the end when it does not close */
function quoted(s: string, i: number, q: string): number {
  for (let j = i + 1; j < s.length; j++) {
    if (s[j] !== q) continue
    if (s[j + 1] !== q) return j + 1
    j++
  }
  return s.length
}

/** past the brackets that open at `i` (`'` escapes the next character) */
function bracketed(s: string, i: number): number {
  let depth = 0
  for (let j = i; j < s.length; j++) {
    if (s[j] === "'") j++
    else if (s[j] === '[') depth++
    else if (s[j] === ']' && --depth === 0) return j + 1
  }
  return s.length
}

const isFunction = (name: string) => {
  const n = stripFnPrefix(name)
  return ARITY[n] !== undefined || Object.hasOwn(FUNCTIONS, n)
}

/**
 * The formula with what was meant written as Excel reads it: a long dash, "≥" or curly quotes of a document as the
 * plain signs, no space between a function and its bracket, quotes round a sheet name that needs them, a trimmed
 * reference as the function a file writes for it, an open end of a column as its last row. What stands in quotes or in
 * the brackets of a structured reference is never touched.
 */
export function plainSigns(f: string, book: Book = {}): string {
  let out = ''
  let i = 0
  const n = f.length
  const at = (re: RegExp) => {
    re.lastIndex = i
    return re.exec(f)
  }
  /** whether a name may start here (not in the middle of one, and no second part of a range) */
  const starts = () => i === 0 || !/[\p{L}\p{N}_.$!:]/u.test(f[i - 1])
  while (i < n) {
    const ch = f[i]
    let j = i + 1
    if (ch !== '"' && ch !== '#' && starts()) {
      const t = at(TRIMMED)
      if (t) {
        out += `_xlfn._TRO_${TRO[t[3]]}(${t[1]}${t[2]}:${t[4]})`
        i += t[0].length
        continue
      }
      const o = at(OPEN_END)
      if (o && colIndex(o[2]) <= MAX_COL && colIndex(o[6]) <= MAX_COL && !book.names?.has(o[6].toLowerCase())) {
        out += `${o[0]}$${MAX_ROW + 1}`
        i += o[0].length
        continue
      }
    }
    if (ch === '"' || ch === "'") {
      j = quoted(f, i, ch)
      // (what follows the name of a sheet is of the sheet: not looked at as the start of a reference)
      if (ch === "'" && f[j] === '!') j++
    } else if (ch === '[' && !/^\[\d+\][\w.\u00a1-\uffff]+!/.test(f.slice(i))) j = bracketed(f, i)
    else if (ch === '#') {
      if (at(ERROR_LITERAL)) j = ERROR_LITERAL.lastIndex
    } else if (OPEN_DOUBLE.includes(ch)) {
      let k = i + 1
      while (k < n && !CLOSE_DOUBLE.includes(f[k])) k++
      if (k < n) {
        // (a straight quote inside is one of the text, written twice)
        out += `"${f.slice(i + 1, k).replace(/""?/g, '""')}"`
        i = k + 1
        continue
      }
    } else if (ch === '\u2018') {
      const k = f.indexOf('\u2019!', i + 1)
      if (k > 0) {
        out += `'${f.slice(i + 1, k).replace(/'/g, "''")}'`
        i = k + 1
        continue
      }
    } else if (ch === '[' || RUN.test(ch)) {
      // a sheet (or First:Last, or one of another workbook) before "!": its name is taken whole, signs and all
      const prefix = at(/(?:\[\d+\])?[\w.$\\\u00a1-\uffff]+(?::[\w.$\\\u00a1-\uffff]+)?!/y)
      if (prefix) {
        const sheet = prefix[0].slice(0, -1)
        const parts = sheet.replace(/^\[\d+\]/, '').split(':')
        if (parts.every((p) => UNQUOTED.test(p))) {
          out += prefix[0]
          i += prefix[0].length
          continue
        }
        // ("=A1–Sheet2!B1": a sum with a sheet after it, not a sheet of that name)
        const sum = !!book.sheets && !parts.some((p) => book.sheets!.has(p.toLowerCase())) && [...sheet].some((c, k) => c in SIGNS && book.sheets!.has(sheet.slice(k + 1).toLowerCase()))
        if (!sum) {
          out += `'${sheet}'!`
          i += prefix[0].length
          continue
        }
      }
      if (ch in SIGNS) {
        out += SIGNS[ch]
        i++
        continue
      }
      if (ch !== '[') {
        while (isRun(f[j])) j++
        const word = f.slice(i, j)
        let k = j
        while (k < n && (/\s/.test(f[k]) || SIGNS[f[k]] === '')) k++
        if (k > j && f[k] === '(' && isFunction(word)) {
          out += word
          i = k
          continue
        }
      }
    } else if (ch in SIGNS) {
      out += SIGNS[ch]
      i++
      continue
    }
    out += f.slice(i, j)
    i = j
  }
  return out
}

// ---------------------------------------------------------------- calls, and the names of LET and LAMBDA

/** the tokens without white space, and for each `(` or `{` the place of what closes it */
function read(f: string): { toks: Token[]; close: Int32Array } | undefined {
  let toks: Token[]
  try {
    toks = tokenize(f).filter((t) => t.t !== 'ws')
  } catch {
    return undefined
  }
  const close = new Int32Array(toks.length).fill(-1)
  const open: number[] = []
  toks.forEach((t, i) => {
    if (t.t !== 'punc') return
    if (t.v === '(' || t.v === '{') open.push(i)
    else if ((t.v === ')' || t.v === '}') && open.length) close[open.pop()!] = i
  })
  return { toks, close }
}

/** the arguments of the call whose name is token `i`: [first, past the last) of each */
function argsOf(toks: Token[], close: Int32Array, i: number): [number, number][] | undefined {
  const end = close[i + 1] ?? -1
  if (end < 0) return undefined
  if (end === i + 2) return []
  const out: [number, number][] = []
  let from = i + 2
  for (let k = from; k <= end; k++) {
    const t = toks[k]
    if (k === end || (t.t === 'punc' && t.v === ',')) {
      out.push([from, k])
      from = k + 1
    } else if (t.t === 'punc' && close[k] > k) k = close[k]
  }
  return out
}

function splice(f: string, edits: Map<Token, string>): string {
  let out = ''
  let pos = 0
  for (const [t, now] of [...edits].sort((a, b) => a[0].s - b[0].s)) {
    out += f.slice(pos, t.s) + now
    pos = t.e
  }
  return out + f.slice(pos)
}

/** a name of LET / LAMBDA without what a file puts around it (lower case) */
const bare = (name: string) => name.replace(/^\[|\]$/g, '').trim().replace(/^_xl(?:pm|op)\./i, '').toLowerCase()

/**
 * A name of LET or a parameter of LAMBDA that is the address of a cell ("x1", "qty1") is none Excel takes: it gets a
 * "_" after it, everywhere it stands for the name.
 */
export function renameCellNames(f: string): string {
  if (!/\b(?:LET|LAMBDA)\s*\(/i.test(f)) return f
  const r = read(f)
  if (!r) return f
  const { toks, close } = r
  const src = (t: Token) => f.slice(t.s, t.e)
  const edits = new Map<Token, string>()
  const taken = new Set(toks.map((t) => src(t).toLowerCase()))
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.t !== 'func' || (t.v !== 'LET' && t.v !== 'LAMBDA')) continue
    const args = argsOf(toks, close, i)
    if (!args) continue
    args.forEach(([from, to], a) => {
      if (a === args.length - 1 || (t.v === 'LET' && a % 2) || to !== from + 1) return
      const name = toks[from]
      if (name.t !== 'ref' || name.ref.kind !== 'cell' || !/^[A-Za-z]+\d+$/.test(src(name))) return
      const word = src(name).toLowerCase()
      let now = `${src(name)}_`
      while (taken.has(now.toLowerCase())) now += '_'
      taken.add(now.toLowerCase())
      edits.set(name, now)
      // (a value of LET is read before its name is one: there the address still means the cell)
      for (let k = t.v === 'LET' ? args[a + 1][1] : to; k < close[i + 1]; k++) {
        const x = toks[k]
        if (!edits.has(x) && ((x.t === 'ref' && !x.ref.sheet && src(x).toLowerCase() === word) || (x.t === 'func' && src(x).toLowerCase() === word))) edits.set(x, now)
      }
    })
  }
  return edits.size ? splice(f, edits) : f
}

/** a formula as it is taken from typing: what was meant, written as Excel reads it */
export const asExcel = (f: string, book?: Book): string => renameCellNames(plainSigns(f, book))

// ---------------------------------------------------------------- what cannot be a formula of Excel

export type ExcelFault =
  /**
   * too few or too many arguments, a value where a function takes cells, a name of LET / LAMBDA used twice or none at
   * all, nothing to calculate, "C" or "R" taken for a name (they mean a column and a row)
   */
  | { kind: 'few' | 'many' | 'range' | 'twice' | 'noName' | 'empty' | 'rc'; name: string }
  /** a number larger than Excel takes */
  | { kind: 'big'; name?: undefined }
  /** no formula of Excel's grammar: there is nothing to say of it but that */
  | { kind: 'grammar'; name?: undefined }

/** the faults a function that Excel does not know would not have: written so, the formula stays in the file */
const OF_ARGS = new Set<ExcelFault['kind']>(['few', 'many', 'range'])

/** what an argument that has to be cells may not be */
const VALUES = new Set<Ast['type']>(['num', 'str', 'bool', 'array', 'unary', 'percent', 'binary'])

const isValue = (a: Ast): boolean => VALUES.has(a.type) || (a.type === 'call' && a.name !== INTERSECT && ARITY[a.name] !== undefined && !GIVE_CELLS.has(a.name))

/** the faults of the calls of a formula; `params`: gets the names LET and LAMBDA give (lower case) */
function callFaults(f: string, each: (t: Token & { t: 'func' }, fault: 'few' | 'many' | 'range' | 'twice' | 'noName' | 'empty') => void, params?: Set<string>): void {
  const r = read(f)
  if (!r) return
  const { toks, close } = r
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    // (what a file marks as a function of no program takes what it takes)
    if (t.t !== 'func' || /^__?xludf\./i.test(f.slice(t.s, t.e))) continue
    const count = ARITY[t.v]
    const args = count && argsOf(toks, close, i)
    if (!args) continue
    if (args.length < count[0]) each(t, 'few')
    // (more than any function takes is said by the limits of a formula)
    else if (args.length > count[1] && count[1] < 255) each(t, 'many')
    else if (PAIRS[t.v] !== undefined && args.length % 2 !== PAIRS[t.v]) each(t, 'few')
    else if (t.v === 'LET' || t.v === 'LAMBDA') {
      const seen = new Set<string>()
      for (let a = 0; a < args.length - 1; a += t.v === 'LET' ? 2 : 1) {
        const [from, to] = args[a]
        const name = toks[from]
        if (to !== from + 1 || name.t !== 'name' || name.sheet !== undefined) each(t, 'noName')
        else if (seen.has(bare(name.v))) each(t, 'twice')
        else seen.add(bare(name.v))
      }
      seen.forEach((name) => params?.add(name))
      const [from, to] = args[args.length - 1]
      if (from === to) each(t, 'empty')
    } else {
      const cells = RANGE_ARGS[t.v]
      const bad =
        cells &&
        args.some(([from, to], a) => {
          if (!cells(a) || from === to) return false
          try {
            return isValue(parseFormula(f.slice(toks[from].s, toks[to - 1].e)))
          } catch {
            return false
          }
        })
      if (bad) each(t, 'range')
    }
  }
}

/** a name of these holds a sign no name of Excel does */
const NO_NAME = /^\.|\$|[\p{Sm}\p{Pd}\p{Pi}\p{Pf}\p{Ps}\p{Pe}\p{Zs}\u2018\u201a\u201e\u2026\u3001\u3002\uff01\uff0c\uff1a\uff1b\uff1f]/u

/** whether the tree is one of Excel's grammar: what a colon, a space or a comma in brackets join are cells */
function grammar(a: Ast, book: Book, params: Set<string>): ExcelFault | undefined {
  const first = (list: Ast[], cells = false): ExcelFault | undefined => {
    for (const x of list) {
      const fault = cells && VALUES.has(x.type) ? ({ kind: 'grammar' } as const) : grammar(x, book, params)
      if (fault) return fault
    }
    return undefined
  }
  const named = (name: string): ExcelFault | undefined => {
    if (name.includes('[') || book.names?.has(name.toLowerCase()) || params.has(bare(name))) return undefined
    if (/^[cr]$/i.test(name)) return { kind: 'rc', name: name.toUpperCase() }
    return NO_NAME.test(name) ? { kind: 'grammar' } : undefined
  }
  switch (a.type) {
    case 'num':
      return Math.abs(a.value) <= MAX_NUMBER ? undefined : { kind: 'big' }
    case 'name':
      return named(a.name)
    case 'unary':
    case 'percent':
      return grammar(a.arg, book, params)
    case 'binary':
      return first([a.left, a.right])
    case 'range':
      return first([a.left, a.right], true)
    case 'union':
      return first(a.items, true)
    case 'invoke':
      return first([a.fn], true) ?? first(a.args)
    case 'call':
      if (a.name === INTERSECT) return first(a.args, true)
      return named(a.name) ?? first(a.args)
    default:
      return undefined
  }
}

/** what keeps a formula that parses from being one of Excel (`f` without "=", as `asExcel` gives it) */
export function excelFault(f: string, book: Book = {}): ExcelFault | undefined {
  let fault: ExcelFault | undefined
  const params = new Set<string>()
  callFaults(f, (t, kind) => (fault ??= { kind, name: t.v }), params)
  if (fault) return fault
  try {
    return grammar(parseFormula(f), book, params)
  } catch {
    return undefined
  }
}

// ---------------------------------------------------------------- the way out

/** "-5:00", "+7:00" with a sign: an offset or a time, never meant as rows */
export const SIGNED_TIME = /^[+-]\s*\d{1,4}:[0-5]\d(?::[0-5]\d(?:\.\d+)?)?$/

/**
 * A function Excel does not have, or one with arguments it does not take, written as a function of no program
 * (`_xludf.`), which Excel opens and shows as #NAME?.
 */
export function xludf(f: string, book: Book = {}): string {
  if (!f.includes('(')) return f
  const r = read(f)
  if (!r) return f
  const params = new Set<string>()
  const edits = new Map<number, Token>()
  callFaults(
    f,
    (t, kind) => {
      if (OF_ARGS.has(kind)) edits.set(t.s, t)
    },
    params,
  )
  for (const t of r.toks) {
    if (t.t !== 'func') continue
    const src = f.slice(t.s, t.e)
    // (C and R are no names of a function either way: `excelFault` says so)
    if (src.startsWith('_') || ARITY[t.v] || /^[cr]$/i.test(src) || book.names?.has(src.toLowerCase()) || params.has(src.toLowerCase())) continue
    if (MACRO_NAMES.has(t.v) || (book.foreign ? Object.hasOwn(FUNCTIONS, t.v) : !book.macros)) edits.set(t.s, t)
  }
  return edits.size ? splice(f, new Map([...edits.values()].map((t) => [t, `_xludf.${f.slice(t.s, t.e).replace(/^(?:_xlfn\.|_xlws\.)+/i, '')}`]))) : f
}

/**
 * The row of an address, up to the last one of a sheet in any case. Formulas that differ in such rows only are right or
 * wrong alike, and the rows of a column are full of them.
 */
const ROW = /(?<![\w.])(\$?[A-Z]{1,3}\$?)[1-9]\d{0,5}(?![\w.(!])/g
/** the shapes of formulas that needed nothing, in a workbook that gives them no names to lean on */
const right = new Set<string>()

/**
 * The formula as a file holds it (`withFunctionPrefixes`), made one Excel reads where it came from elsewhere (a file of
 * another program, an older version, a room). `text`: nothing Excel would take is left of it, and the cell is written
 * as that text.
 */
export function formulaForFile(f: string, book: Book = {}, table?: string): { f: string } | { text: string } {
  const shape = f.replace(ROW, '$11')
  if (right.has(shape)) return { f: withFunctionPrefixes(f, table) }
  // (names of the workbook only excuse a formula: one that is right without them is right in every workbook)
  if (asExcel(f) === f) {
    const out = withFunctionPrefixes(f, table)
    if (xludf(out) === out && !excelFault(out)) {
      if (right.size >= 2000) right.clear()
      right.add(shape)
      return { f: out }
    }
  }
  const out = xludf(withFunctionPrefixes(asExcel(f, book), table), book)
  const fault = excelFault(out, book)
  if (!fault || OF_ARGS.has(fault.kind)) return { f: out }
  return { text: SIGNED_TIME.test(f) ? f : `=${f}` }
}

/** the argument LibreOffice leaves out and Excel needs, as LibreOffice writes it into a workbook of its own */
const LEFT_OUT: Record<string, string> = { ROUND: ',0', ROUNDUP: ',0', ROUNDDOWN: ',0', IF: ',TRUE()' }

/** a formula of another program (ODS) with the arguments it leaves out given, and what Excel does not have marked */
export function foreignFormula(f: string): string {
  const r = f.includes('(') ? read(f) : undefined
  const edits = new Map<Token, string>()
  r?.toks.forEach((t, i) => {
    if (t.t !== 'func' || !Object.hasOwn(LEFT_OUT, t.v) || argsOf(r.toks, r.close, i)?.length !== 1) return
    const end = r.toks[r.close[i + 1]]
    edits.set(end, LEFT_OUT[t.v] + ')')
  })
  return xludf(edits.size ? splice(f, edits) : f, { macros: true, foreign: true })
}

/**
 * The formula of a validation as a file holds it: Excel takes no structured reference there, so a table or a column of
 * one is read through INDIRECT, which goes on growing with the table.
 */
export function ruleForFile(f: string, tables: readonly string[], book: Book = {}): string {
  const g = asExcel(f, book)
  const r = read(g)
  const names = new Set(tables.map((n) => n.toLowerCase()))
  const edits = new Map<Token, string>()
  for (const t of r?.toks ?? []) {
    if (t.t !== 'name' || t.sheet !== undefined) continue
    const table = t.v.slice(0, t.v.indexOf('[') < 0 ? undefined : t.v.indexOf('[')).toLowerCase()
    if (names.has(table)) edits.set(t, `INDIRECT("${g.slice(t.s, t.e).replace(/"/g, '""')}")`)
  }
  return xludf(edits.size ? splice(g, edits) : g, book)
}
