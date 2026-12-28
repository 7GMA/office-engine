import { expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { SlideEl } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { SlideView } from '../src/react/pptx/Slide'

const box = { x: 0, y: 0, w: 100, h: 60 }
const line = { c: '#C00000', w: 2 }
const render = (el: SlideEl) => renderToStaticMarkup(
  <SlideView model={{ index: 0, w: 100, h: 60, els: [el] }} client={{} as DocumentClient} scale={1} live={false} />,
)

test('a picture keeps the dash pattern even when it is not cut to a shape', () => {
  const dashed = render({ t: 'pic', box, geom: 'rect', stroke: { ...line, dash: '8 6' } })
  expect(dashed).toContain('stroke-dasharray="8 6"')
  expect(dashed).not.toContain('outline:')
  expect(render({ t: 'pic', box, stroke: line })).toContain('outline:2px solid')
})

test('each side of a table cell keeps its own line style', () => {
  const cell = {
    hidden: false, colSpan: 1, rowSpan: 1,
    bt: { ...line, dash: '8 6 2 6' }, br: { ...line, dash: '2 2' },
    bb: line, bl: { ...line, cmpd: 'dbl' },
  }
  const html = render({ t: 'table', box, cols: [100], rows: [{ h: 60, cells: [cell] }] })
  expect(html).toContain('border-top:2px dashed')
  expect(html).toContain('border-right:2px dotted')
  expect(html).toContain('border-bottom:2px solid')
  expect(html).toContain('border-left:3px double')
})
