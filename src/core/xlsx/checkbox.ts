import { kid, kids, type XEl } from '../xml'

/**
 * Checkboxes of cells (Excel 2024 / 365): a cell's format names an entry of the feature property bag part
 * (`xfComplement i`), which leads to the control the cell is drawn as. The cell's value stays TRUE or FALSE.
 */

export const XF_COMPLEMENT_URI = '{C7286773-470A-42A8-94C5-96B5CB345126}'
/** the values of `xfComplement i` that make a checkbox, of the part's root element */
export function checkboxComplements(root: XEl | undefined): Set<number> {
  const bags = kids(root, 'bag')
  const named = (bag: XEl | undefined, k: string) => {
    const id = kids(bag, 'bagId').find((x) => x.a.k === k)
    return id ? bags[Number(id.t)] : undefined
  }
  const out = new Set<number>()
  const mapped = kids(kid(bags.find((b) => b.a.type === 'XFComplements'), 'a'), 'bagId')
  mapped.forEach((id, i) => {
    if (named(named(bags[Number(id.t)], 'XFControls'), 'CellControl')?.a.type === 'Checkbox') out.add(i)
  })
  return out
}
