/**
 * What the commands of the editor can do with an element of a slide, told by the model: a button that is enabled here
 * changes something, and `editShapes` (edit.ts) does it to the same shapes.
 */
import { LINE_GEOMS } from './geometry'
import type { SlideModel } from './types'

export interface Takes {
  /** a fill: of a shape or a picture, of a group each it holds. A table, a chart or a diagram has none of its own */
  fill: boolean
  /** an outline: color, weight and dash (a line has these and no fill) */
  line: boolean
  /** turning and flipping: not of a graphic frame (a table, a chart, a diagram) */
  turn: boolean
  /** the ids of the text boxes a vertical alignment is set on (of a group each it holds) */
  texts: number[]
}

export function takes(model: SlideModel | undefined, top: number): Takes {
  const frame = !!model?.frames?.includes(top)
  const els = frame ? [] : (model?.els.filter((e) => e.top === top && !e.framed) ?? [])
  return {
    fill: els.some((e) => e.t === 'pic' || (e.t === 'shape' && !LINE_GEOMS.has(e.geom))),
    line: els.some((e) => e.t === 'pic' || e.t === 'shape'),
    turn: !!model && !frame,
    texts: els.flatMap((e) => (e.t === 'shape' && e.sid !== undefined && e.text ? [e.sid] : [])),
  }
}
