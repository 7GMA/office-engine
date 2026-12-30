/**
 * A workbook says which calculation engine last computed it (RECALCID). One that an old one did, or none says, is
 * computed when opened: LibreOffice writes 0 over the text results of formulas and an old engine's number (#1241).
 */
import { describe, expect, test } from 'bun:test'
import { convertCfb } from '../src/core/legacy'
import { Engine } from '../src/core/worker/engine'
import type { BlockOut, SheetProgress } from '../src/core/xlsx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { cat, formula, label, number, ptg, rec, str16, u16, u32, u8, xlsFile, type Bytes } from './xls-builder'

const recalcId = (build: number) => rec(0x01c1, u16(0x01c1), u16(0), u32(build))
const name = (s: string) => [u8(s.length), u8(0), [...s].map((c) => c.charCodeAt(0))].flat()
// an add-in function this engine does not have, and a reference into another workbook
const links = [
  rec(0x01ae, u16(1), u16(0x3a01)),
  rec(0x0023, u16(0), u32(0), name('MYFUNC'), u16(2), u8(0x1c), u8(0x17)),
  rec(0x01ae, u16(1), u16(5), u8(0), [...'other'].map((c) => c.charCodeAt(0)), str16('Sheet1')),
  rec(0x0017, u16(2), u16(0), u16(0xfffe), u16(0xfffe), u16(1), u16(0), u16(0)),
]

/** A1 = 8; B1 =IF(A1>=5,"Pass","Fail") and C1 ="x: "&A1 stored as 0; D1 =MYFUNC(A1) stored 41; E1 of another file, 99; F1 =A1*2 stored 3 */
function book(head: Bytes[]) {
  return xlsFile({
    head,
    sheets: [
      {
        name: 'S',
        records: [
          number(0, 0, 8),
          formula(0, 1, cat(ptg.ref(0, 0), ptg.int(5), ptg.op(0x0c), ptg.attrIf(10), ptg.str('Pass'), ptg.str('Fail'), ptg.funcVar(1, 3))),
          formula(0, 2, cat(ptg.str('x: '), ptg.ref(0, 0), ptg.op(0x08))),
          formula(0, 3, cat(ptg.nameX(0, 1), ptg.ref(0, 0), ptg.funcVar(255, 2)), 41),
          formula(0, 4, cat(ptg.ref3d(1, 0, 0)), 99),
          formula(0, 5, cat(ptg.ref(0, 0), ptg.int(2), ptg.op(0x05)), 3),
          label(1, 0, 'end'),
        ],
      },
    ],
  })
}

async function cells(bytes: Uint8Array<ArrayBuffer>) {
  const progress: SheetProgress[] = []
  const engine = new Engine((event, data) => event === 'xlsx:progress' && progress.push(data as SheetProgress))
  await engine.open(new Blob([bytes]), { name: 'book.xls' })
  await engine.call('xlsx.load', [0])
  for (const from = Date.now(); !progress.some((p) => p.done) && Date.now() - from < 4000; ) await new Promise((r) => setTimeout(r, 5))
  await engine.call('xlsx.stats', [0, { r0: 0, c0: 0, r1: 0, c1: 0 }])
  const block = (await engine.call('xlsx.block', [0, 0, 10])) as BlockOut
  return [1, 2, 3, 4, 5].map((c) => block.rows.find((r) => r.r === 0)!.cells.find((x) => x[0] === c)?.[1] ?? '')
}
const asksToCompute = async (bytes: Uint8Array) => (await (await ZipArchive.open(new BlobSource((await convertCfb(bytes)).file))).text('xl/workbook.xml')).includes('fullCalcOnLoad="1"')

const HEAD = [...links]

describe('xls: results of an old or unnamed calculation engine', () => {
  for (const [what, head] of [['LibreOffice’s', [recalcId(101716)]], ['none', []]] as const) {
    test(`${what}: computed, and what cannot be computed keeps the file's result`, async () => {
      const file = book([...HEAD, ...head])
      expect(await asksToCompute(file)).toBe(true)
      const got = await cells(file)
      expect(got.slice(0, 2)).toEqual(['Pass', 'x: 8'])
      expect(got.slice(2, 4)).toEqual(['41', '99'])
      expect(got[4]).toBe('16')
    })
  }

  for (const build of [114210, 191029]) {
    test(`an Excel's own (${build}): the results stay`, async () => {
      const file = book([...HEAD, recalcId(build)])
      expect(await asksToCompute(file)).toBe(false)
      expect(await cells(file)).toEqual(['0', '0', '41', '99', '3'])
    })
  }

  test('a workbook without formulas asks for nothing', async () => {
    expect(await asksToCompute(xlsFile({ sheets: [{ name: 'S', records: [number(0, 0, 1)] }] }))).toBe(false)
  })
})
