import { createElement, type ReactElement } from 'react'
import type { MNode } from '../../core/math/tex'

/** a MathML tree as elements (React puts them in the MathML namespace under `math`) */
export function mathEl(n: MNode, key?: number): ReactElement {
  return createElement(n.t, { key, ...n.a }, n.x ?? n.k?.map(mathEl))
}
