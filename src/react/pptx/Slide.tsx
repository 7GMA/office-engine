import { memo, useId, useMemo, useRef, type CSSProperties, type MouseEvent as ReactMouseEvent, type ReactNode } from 'react'
import { cssColor, cssPaint } from '../../core/color'
import { compoundLines, isCompound, pathData } from '../../core/pptx/lines'
import type { Box, ClickAction, Fill, Shadow, SlideEl, SlideModel, Stroke, SlideTabStop, TCell, TextBody, TPara, TRun } from '../../core/pptx/types'
import { underlineOf } from '../../core/pptx/underline'
import { parsePath } from '../../core/draw/path'
import { symbolShown } from '../../core/symbol'
import { openHref } from '../../core/url'
import type { DocumentClient } from '../../core/worker/client'
import { chartUrl } from '../common/chart'
import { useIsoLayoutEffect, useMediaUrl } from '../common/hooks'
import { mathEl } from '../common/math'
import { layoutParas, tabPieces, tabsAttr } from '../docx/tabs'
import { useStrings } from '../strings'
import { LINE_GEOMS, lineEnds, pictureOutline, shapeParts } from '../../core/pptx/geometry'
import { fitDiagram, LUMA, pathFill, patternMix, pictureLevels } from '../../core/pptx/paint'
import { patternSvg } from '../../core/pattern'
import { getSel } from '../edit/input'

/**
 * A click on a field or an equation (one thing, not editable) puts the caret beside it, on the side clicked: inside it
 * nothing typed would reach the text.
 */
export function caretBeside(atom: Element, x: number) {
  const s = getSel(atom)
  // (a drag across it is left as it is)
  if (!s?.isCollapsed) return
  const box = atom.getBoundingClientRect()
  const at = Array.prototype.indexOf.call(atom.parentNode!.childNodes, atom)
  s.collapse(atom.parentNode, x > box.left + box.width / 2 ? at + 1 : at)
}

function boxStyle(b: Box): CSSProperties {
  const t: string[] = []
  if (b.rot) t.push(`rotate(${b.rot}deg)`)
  return { left: b.x, top: b.y, width: b.w, height: b.h, transform: t.length ? t.join(' ') : undefined }
}

/**
 * A fill as CSS. `background` loads what a url() in it names, so a color or gradient of the model (read from the
 * file, or sent by a peer) is only used when it is exactly that: see `cssColor`.
 */
function fillCss(fill: Fill | undefined, url: string | null | undefined): CSSProperties | undefined {
  if (!fill) return undefined
  switch (fill.t) {
    case 'solid': {
      const c = cssColor(fill.c)
      if (!c) return undefined
      if (!fill.patt) return { background: c }
      const bg = cssColor(fill.patt.bg)
      if (!bg) return { background: c }
      return {
        // (the two colors mixed, under the tiles: what shows where a host's content policy lets no data: picture in)
        ...(opaque(c) && opaque(bg) ? { backgroundColor: patternMix(c, bg, fill.patt.prst) } : {}),
        backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(patternSvg(fill.patt.prst, c, bg))}")`,
        backgroundSize: '8px 8px',
        backgroundRepeat: 'repeat',
      }
    }
    case 'grad': {
      const css = cssPaint(fill.css)
      return css ? { background: css } : undefined
    }
    case 'img':
      return url && url !== 'unsupported'
        ? { backgroundImage: `url("${url}")`, backgroundSize: fill.tile ? 'auto' : '100% 100%', backgroundRepeat: fill.tile ? 'repeat' : 'no-repeat' }
        : undefined
    default:
      return undefined
  }
}

function useFillCss(client: DocumentClient, fill: Fill | undefined, enabled: boolean): CSSProperties | undefined {
  return fillCss(fill, useMediaUrl(client, fill?.t === 'img' ? fill.target : undefined, enabled))
}

/** an underline that CSS cannot put on the same element as a line through: the line through goes inside */
const struckApart = (r: TRun) => !!(r.strike && r.u && r.uStyle && underlineOf(r.uStyle).style !== 'solid')

function runStyle(r: TRun): CSSProperties {
  const s: CSSProperties = { fontSize: `${r.baseline ? r.sz * 0.65 : r.sz}pt` }
  if (r.b) s.fontWeight = 700
  if (r.i) s.fontStyle = 'italic'
  const deco = [r.u ? 'underline' : '', r.strike && !struckApart(r) ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) s.textDecoration = deco
  if (r.u && r.uStyle) {
    const { style, heavy } = underlineOf(r.uStyle)
    if (style !== 'solid') s.textDecorationStyle = style
    if (heavy) s.textDecorationThickness = '0.12em'
  }
  if (r.spc) s.letterSpacing = `${r.spc}pt`
  if (r.smallCaps) s.fontVariantCaps = 'small-caps'
  if (r.color) s.color = cssColor(r.color)
  // (a symbol font after the text's own, for the pictures that have no Unicode character; in the editor and in a
  // picture of the slide alike)
  if (r.font || r.sym) s.fontFamily = [r.font ?? (r.sym && 'Calibri'), r.sym && `"${r.sym}"`].filter(Boolean).join(', ')
  if (r.baseline) s.verticalAlign = r.baseline > 0 ? 'super' : 'sub'
  if (r.caps) s.textTransform = 'uppercase'
  if (r.hl) s.background = cssColor(r.hl)
  return s
}

/** what a slide show reads off the element clicked; an address only as `openHref` lets it through */
function actionData({ href, jump, show }: ClickAction) {
  const url = openHref(href)
  if (show === undefined && jump === undefined && !url) return undefined
  return { 'data-act': '', 'data-show': show, 'data-jump': show === undefined ? jump : undefined, 'data-href': url }
}

export interface TextEdit {
  /** contentEditable root callback */
  root: (el: HTMLDivElement | null) => void
}

/** what a run draws: its equation typeset (`alone` in its paragraph: on a line of its own), else its text */
function runContent(r: TRun, tabbed: boolean, alone: boolean): ReactNode {
  if (r.math) return mathEl(alone && r.math.a?.displaystyle ? { ...r.math, a: { ...r.math.a, display: 'block' } } : r.math)
  const text = r.sym ? symbolShown(r.text, r.sym) : r.text
  const out = tabbed ? tabPieces(text) : text
  return struckApart(r) ? <span style={{ textDecoration: 'line-through' }}>{out}</span> : out
}

/** tabs of one text laid out to their stops: of more, the rest are left to the browser (each costs a layout) */
const MAX_LAID_TABS = 1000

/** the paragraphs of `text` whose tabs are laid out: those that have one, up to `MAX_LAID_TABS` tabs together */
function tabbedParas(text: TextBody): Set<TPara> {
  const out = new Set<TPara>()
  // (vertical text keeps the browser's tabs: the layout goes across)
  if (text.vert) return out
  let left = MAX_LAID_TABS
  for (const p of text.paras) {
    let n = 0
    for (const r of p.runs) for (let i = r.text.indexOf('\t'); i >= 0 && n <= left; i = r.text.indexOf('\t', i + 1)) n++
    if (!n || n > left) continue
    left -= n
    out.add(p)
  }
  return out
}

/** lays out the tabs of `paras`, all read before any is written (one text after another would lay the page out once for each) */
function layUpright(paras: Iterable<HTMLElement>) {
  // (measured upright: the boxes of turned text are not those of its lines)
  const turned = new Map<HTMLElement, string>()
  for (const p of paras) for (let e = p.parentElement; e; e = e.parentElement) if (e.style.transform.includes('rotate')) turned.set(e, e.style.transform)
  for (const e of turned.keys()) e.style.transform = 'none'
  layoutParas(paras)
  for (const [e, t] of turned) e.style.transform = t
}

/**
 * Places the tabs of a slide's paragraphs at their stops: all of them when the slide is drawn, gets a size (a hidden one
 * has nothing to measure by) or a font has loaded; while a text is edited, those of that text alone, so that a key costs
 * nothing for the others.
 */
function useTabStops(model: SlideModel, edited: TextBody | undefined) {
  const root = useRef<HTMLDivElement>(null)
  useIsoLayoutEffect(() => {
    const el = root.current
    if (!el) return
    let laid = false
    const lay = () => {
      const paras = el.querySelectorAll<HTMLElement>('[data-tabs]')
      laid = !paras.length || el.getBoundingClientRect().width > 0
      if (laid && paras.length) layUpright(paras)
    }
    lay()
    const sized = new ResizeObserver(() => laid || lay())
    sized.observe(el)
    const fonts = el.ownerDocument.fonts
    fonts?.addEventListener('loadingdone', lay)
    return () => {
      sized.disconnect()
      fonts?.removeEventListener('loadingdone', lay)
    }
  }, [model])
  // the box being edited, and the one just left, which is drawn anew as well
  const was = useRef<Element | null>(null)
  useIsoLayoutEffect(() => {
    const el = root.current
    if (!el) return
    const now = edited ? el.querySelector('.de-txt-edit') : null
    const boxes = new Set([was.current, now])
    was.current = now
    const paras = Array.from(boxes).flatMap((b) => (b && el.contains(b) ? Array.from(b.querySelectorAll<HTMLElement>('[data-tabs]')) : []))
    if (paras.length && el.getBoundingClientRect().width > 0) layUpright(paras)
  }, [edited])
  return root
}

const tabStopsAttr = (tabs: SlideTabStop[] | undefined) => tabsAttr(tabs?.map((t) => ({ pos: t.pos * 0.75, a: t.a })))

/** (drawn again only when its text is: a key typed in one box of a slide leaves the others as they are) */
export const TextView = memo(function TextView({ text, flow, edit, bare }: { text: TextBody; flow?: boolean; edit?: TextEdit; /** nothing is drawn around the text */ bare?: boolean }) {
  const str = useStrings()
  const prompt = text.ph && { title: str.pptx.placeholderTitle, subtitle: str.pptx.placeholderSubtitle, text: str.pptx.placeholder }[text.ph]
  const tabbed = tabbedParas(text)
  const [l, t, r, b] = text.ins
  const style: CSSProperties = {
    ...(flow ? { position: 'relative', inset: 'auto', minHeight: '100%' } : {}),
    padding: `${t}px ${r}px ${b}px ${l}px`,
    justifyContent: text.anchor === 'ctr' ? 'center' : text.anchor === 'b' ? 'flex-end' : 'flex-start',
  }
  if (text.vert) style.writingMode = text.vert === 'vert270' ? 'sideways-lr' : 'vertical-rl'
  // (turned about the box's centre, the editor's caret and selection with it)
  if (text.rot) style.transform = `rotate(${text.rot}deg)`
  // columns filled one after the other, as PowerPoint fills them. CSS columns are no flex box: they are in a block of
  // their own, no taller than the text box, which the box anchors as a whole (as the PDF does)
  const cols = text.cols && text.cols.n > 1 ? text.cols : undefined
  // (vertical text with columns is as it was, a block at the top: its columns run the other way, and "no taller than
  // the box" is not what bounds them)
  // (a block centred between the sides, `anchorCtr`, is one of its own too: as wide as its widest line)
  const centred = !!text.anchorCtr && !text.vert
  const anchored = (!!cols && !text.vert) || centred
  if (cols && !anchored) Object.assign(style, { display: 'block', columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto' })
  const colsStyle: CSSProperties | undefined = anchored
    ? { ...(cols ? { columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto', maxHeight: '100%' } : {}), ...(centred ? { alignSelf: 'center', maxWidth: '100%', minWidth: '1em' } : {}), ...(edit ? { outline: 'none' } : {}) }
    : undefined
  // (a placeholder says what goes in it; a shape drawn by hand says nothing, and is framed where it could not be seen)
  if (text.empty && !edit) return <div className="de-txt" style={style} data-placeholder={prompt} data-frame={text.ph || bare ? '' : undefined} />
  const box = text.wrap ? 'de-txt' : 'de-txt de-nowrap'
  const body = (
    <div
      ref={edit?.root}
      className={anchored ? undefined : box + (edit ? ' de-txt-edit' : '')}
      style={anchored ? colsStyle : style}
      data-placeholder={prompt}
      contentEditable={edit ? true : undefined}
      suppressContentEditableWarning
      spellCheck={edit ? false : undefined}
    >
      {text.paras.map((p, i) => {
        const ps: CSSProperties = {
          textAlign: p.algn,
          paddingLeft: p.marL || undefined,
          textIndent: p.indent || undefined,
          paddingTop: p.spcBef || undefined,
          paddingBottom: p.spcAft || undefined,
          lineHeight: p.lnPx ? `${p.lnPx}px` : p.lnPct ? +(p.lnPct * 1.2).toFixed(3) : 1.2,
          // (a tab without a stop set goes to the next default one: PowerPoint's is an inch)
          tabSize: `${p.tabDef ?? 96}px`,
        }
        const laid = tabbed.has(p)
        const alone = p.runs.length === 1
        if (!p.runs.length || p.runs.every((x) => !x.text && !x.br)) ps.fontSize = `${p.endSz}pt`
        const hang = p.indent < 0 ? -p.indent : 0
        let o = 0
        const nodes: ReactNode[] = p.runs.map((r, k) => {
          const at = o
          o += r.fld ? 1 : r.br ? 1 : r.text.length
          if (edit) {
            if (r.fld)
              return (
                <span key={k} data-o={at} data-obj="" contentEditable={false} style={runStyle(r)} onMouseUp={(e) => caretBeside(e.currentTarget, e.clientX)}>
                  {runContent(r, laid, alone)}
                </span>
              )
            return (
              <span key={k} data-o={at} style={runStyle(r)}>
                {r.br ? '\n' : runContent(r, laid, alone)}
              </span>
            )
          }
          const href = openHref(r.href)
          return r.br ? (
            <br key={k} />
          ) : href ? (
            <a key={k} href={href} target="_blank" rel="noreferrer noopener" style={{ color: 'inherit' }}>
              <span style={runStyle(r)}>{runContent(r, laid, alone)}</span>
            </a>
          ) : (
            // (a target that is not followed stays readable, as the address of a cell's link does)
            <span key={k} style={runStyle(r)} title={r.href} {...actionData({ jump: r.jump, show: r.show })}>
              {runContent(r, laid, alone)}
            </span>
          )
        })
        const empty = o === 0
        // (a paragraph that ends in a line break ends in an empty line, which the browser does not draw by itself; see
        // `endsInBreak` in docx/render.tsx)
        const end = [...p.runs].reverse().find((r) => r.fld || r.br || r.text)
        const broken = !!end && !end.fld && (end.br || end.text.endsWith('\n'))
        return (
          <div key={`${i}:${p.ver ?? 0}`} style={ps} data-pa={edit ? String(i) : undefined} data-tabs={laid ? tabStopsAttr(p.tabs) : undefined}>
            {p.bullet && !empty && (
              <span
                className="de-bul"
                contentEditable={edit ? false : undefined}
                style={{ minWidth: hang || undefined, paddingRight: hang ? undefined : '0.4em', fontSize: `${p.bullet.sz}pt`, color: cssColor(p.bullet.color), fontFamily: p.bullet.font }}
              >
                {p.bullet.text}
              </span>
            )}
            {nodes}
            {/* the caret and a composition in an empty paragraph have its text's color (not its font: that moves the line) */}
            {empty &&
              (edit ? (
                <span data-o={0} data-empty="" style={{ color: cssColor(p.end?.color) }}>
                  {'\u200B'}
                </span>
              ) : (
                '\u200B'
              ))}
            {broken && (
              <span data-o={edit ? o : undefined} data-empty={edit ? '' : undefined} style={{ fontSize: `${p.endSz}pt` }}>
                {'\u200B'}
              </span>
            )}
          </div>
        )
      })}
    </div>
  )
  if (!anchored) return body
  // (the box being edited is the whole text box, as one without columns: its outline, and a click on the part of it
  // the text does not reach, which keeps the text being edited and puts the caret at the end of the text it is nearer)
  const onBlank = (e: ReactMouseEvent<HTMLDivElement>) => {
    const inner = e.currentTarget.firstElementChild as HTMLElement | null
    if (e.target !== e.currentTarget || !inner) return
    e.preventDefault()
    e.stopPropagation()
    const range = document.createRange()
    range.selectNodeContents(inner)
    range.collapse(e.clientY < inner.getBoundingClientRect().top)
    const sel = window.getSelection()
    sel?.removeAllRanges()
    sel?.addRange(range)
    inner.focus({ preventScroll: true })
  }
  return (
    <div className={box + (edit ? ' de-txt-edit' : '')} style={style} onMouseDown={edit ? onBlank : undefined}>
      {body}
    </div>
  )
})

const END_SIZE = { sm: 2, med: 3, lg: 5 }

/** a line end as PowerPoint draws it: its kind, 2, 3 or 5 times the line's width (at least 2 pt's) across and along */
function Marker({ id, s, end }: { id: string; s: Stroke; end: 'head' | 'tail' }) {
  const kind = end === 'head' ? s.head : s.tail
  const base = Math.max(s.w, 8 / 3) / Math.max(s.w, 0.01)
  const mw = base * END_SIZE[(end === 'head' ? s.headLen : s.tailLen) ?? 'med']
  const mh = base * END_SIZE[(end === 'head' ? s.headW : s.tailW) ?? 'med']
  const color = cssColor(s.c)
  const centred = kind === 'diamond' || kind === 'oval'
  return (
    <marker id={id} viewBox="0 0 10 10" refX={centred ? 5 : 10} refY="5" markerWidth={mw} markerHeight={mh} orient="auto-start-reverse" preserveAspectRatio="none" overflow="visible">
      {kind === 'oval' ? (
        <ellipse cx="5" cy="5" rx="5" ry="5" fill={color} />
      ) : kind === 'arrow' ? (
        <path d="M0 0 L10 5 L0 10" fill="none" stroke={color} strokeWidth={10 / mw} />
      ) : (
        <path d={kind === 'stealth' ? 'M0 0 L10 5 L0 10 L4 5 Z' : kind === 'diamond' ? 'M0 5 L5 0 L10 5 L5 10 Z' : 'M0 0 L10 5 L0 10 Z'} fill={color} />
      )}
    </marker>
  )
}

/** an outer shadow as CSS: of what the element draws (its transparent pixels cast none), turned with it */
function shadowCss(sh: Shadow | undefined): CSSProperties {
  const c = sh && cssColor(sh.c)
  return c ? { filter: `drop-shadow(${+sh.dx.toFixed(2)}px ${+sh.dy.toFixed(2)}px ${+(sh.blur / 2).toFixed(2)}px ${c})` } : {}
}

/** a color with no transparency (`rgba()`, `#rrggbbaa` and `transparent` are not) */
const opaque = (c: string | undefined) => !!c && (/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(c) || /^rgb\(\s*[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?\s*\)$/i.test(c) || (/^[a-z]+$/i.test(c) && c.toLowerCase() !== 'transparent'))

/**
 * What a shadowed shape casts, drawn with no filter where the shape is a plain box: a rectangle, rounded rectangle or
 * ellipse with an opaque fill (and, if any, an opaque solid line, which the shadow takes in as spread) has its own
 * outline for the shadow's, and `box-shadow` draws that without the layer of its own a filter makes (the page paints
 * every filtered element apart: slow on a slide of hundreds). Other shapes keep `shadowCss`.
 */
function boxShadow(el: Extract<SlideEl, { t: 'shape' }>): CSSProperties | undefined {
  const { shadow: sh, stroke: s, fill, box } = el
  const c = sh && cssColor(sh.c)
  if (!sh || !c || el.path || fill?.t !== 'solid' || fill.patt || !opaque(cssColor(fill.c))) return undefined
  if (s && (s.dash || !(s.w > 0) || !opaque(cssColor(s.c)))) return undefined
  const ss = Math.min(box.w, box.h)
  const r =
    el.geom === 'rect' || el.geom === 'flowChartProcess'
      ? 0
      : el.geom === 'ellipse'
        ? '50%'
        : el.geom === 'roundRect'
          ? Math.max(0, Math.min(ss * ((el.adj?.adj ?? 16667) / 100000), ss / 2))
          : undefined
  if (r === undefined) return undefined
  const f = (n: number) => +n.toFixed(2)
  // (a filter's blur is a standard deviation, a box-shadow's twice that)
  return { borderRadius: r, boxShadow: `${f(sh.dx)}px ${f(sh.dy)}px ${f(sh.blur)}px ${f((s?.w ?? 0) / 2)}px ${c}` }
}

export interface SlideEditing {
  sid: number
  /** [row, column]: the text is a cell's of table `sid` */
  cell?: [number, number]
  text: TextBody
  edit: TextEdit
}

/** path data quoted into a CSS value: numbers and commands, nothing that could end the quote */
const clipPathOf = (d: string | null) => (d !== null && /^[\sA-Za-z0-9.,+-]*$/.test(d) ? `path(evenodd, "${d}")` : undefined)

const flipCss = (b: Box) => (b.flipH || b.flipV ? `scale(${b.flipH ? -1 : 1}, ${b.flipV ? -1 : 1})` : undefined)
/** the same for a path of the box's own SVG */
const flipPath = (b: Box) => (b.flipH || b.flipV ? `translate(${b.flipH ? b.w : 0} ${b.flipV ? b.h : 0}) scale(${b.flipH ? -1 : 1} ${b.flipV ? -1 : 1})` : undefined)

/** the lines of a compound line along the path `d` */
function CompoundLine({ d, line, transform }: { d: string; line: Stroke; transform?: string }) {
  return compoundLines(parsePath(d), line.w, line.cmpd!).map((ln, i) => (
    <path key={i} d={pathData(ln.d)} transform={transform} fill="none" stroke={cssColor(line.c) ?? 'none'} strokeWidth={ln.w} strokeDasharray={line.dash} strokeLinejoin="miter" />
  ))
}

function ShapeView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'shape' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  const id = useId().replace(/:/g, '')
  const { box, fill } = el
  const isLine = LINE_GEOMS.has(el.geom)
  const url = useMediaUrl(client, fill?.t === 'img' ? fill.target : undefined, live)
  // (worked out from guides: not again while the shape is as it was, as when something else on its slide is dragged)
  const parts = useMemo(() => shapeParts(el, box.w, box.h), [el, box.w, box.h])
  const flip = flipPath(box)
  const isRect = !isLine && !el.path && (el.geom === 'rect' || el.geom === 'flowChartProcess')
  // one color is painted by the SVG (which can name a url() too); what is more than a color, by a box of CSS under it
  const plain = !isLine && fill?.t === 'solid' && !fill.patt
  const solid = plain ? cssColor(fill.c) : undefined
  const css = !isLine && !plain ? fillCss(fill, url) : undefined
  const s = el.stroke
  const w = Math.max(box.w, 1)
  const h = Math.max(box.h, 1)
  const boxed = !isLine ? boxShadow(el) : undefined
  const lined = parts.filter((p) => p.stroke !== false)
  // (worked out only for a line that has ends: it reads the paths)
  const ends = el.stroke?.head || el.stroke?.tail ? lineEnds(parts, el) : {}
  return (
    <div className="de-el" style={{ ...boxStyle(box), ...(boxed ? {} : shadowCss(el.shadow)) }} data-sid={el.sid !== undefined && el.text ? el.sid : undefined} data-top={el.top} data-unseen={el.unseen || undefined}>
      {boxed && <div className="de-shadow" style={{ position: 'absolute', inset: 0, pointerEvents: 'none', ...boxed }} />}
      {isRect && !s && (solid || css) ? (
        <div style={{ position: 'absolute', inset: 0, ...(css ?? { background: solid }) }} />
      ) : (
        <>
          {css &&
            parts.map((p, i) =>
              p.fill === 'none' ? null : (
                <div key={i} style={{ position: 'absolute', inset: 0, ...(p.fill ? fillCss(pathFill(fill!, p.fill), url) : css), clipPath: isRect ? undefined : clipPathOf(p.d), transform: flipCss(box) }} />
              ),
            )}
          {(solid || s) && (
            <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
              {s && (s.head || s.tail) && (
                <defs>
                  {s.head && <Marker id={`h${id}`} s={s} end="head" />}
                  {s.tail && <Marker id={`t${id}`} s={s} end="tail" />}
                </defs>
              )}
              {parts.map((p, i) => {
                const paint = solid && p.fill !== 'none' ? (p.fill ? cssColor((pathFill(fill!, p.fill) as { c?: string }).c) : solid) : undefined
                const line = p.stroke === false ? undefined : s
                if (!paint && !line) return null
                return (
                  <path
                    key={i}
                    d={p.d}
                    transform={flip}
                    fill={paint ?? 'none'}
                    fillRule="evenodd"
                    // (a compound line is the paths below: this one still carries the line's ends)
                    stroke={isCompound(line?.cmpd) ? 'none' : (cssColor(line?.c) ?? 'none')}
                    strokeWidth={line?.w}
                    strokeDasharray={line?.dash}
                    strokeLinejoin="round"
                    markerStart={line?.head && p === ends.head ? `url(#h${id})` : undefined}
                    markerEnd={line?.tail && p === ends.tail ? `url(#t${id})` : undefined}
                  />
                )
              })}
              {/* (over the fill) */}
              {s && isCompound(s.cmpd) && lined.map((p, i) => <CompoundLine key={`c${i}`} d={p.d} line={s} transform={flip} />)}
            </svg>
          )}
        </>
      )}
      {editing && !editing.cell && editing.sid === el.sid ? <TextView text={editing.text} edit={editing.edit} /> : el.text && <TextView text={el.text} bare={(!el.fill || el.fill.t === 'none') && !el.stroke} />}
    </div>
  )
}

/** a chart drawn from its model at its frame's size; its placeholder box where it cannot be drawn */
function ChartView({ el }: { el: Extract<SlideEl, { t: 'chart' }> }) {
  const str = useStrings()
  const url = chartUrl(el.model, el.box.w, el.box.h)
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), ...(url ? {} : { display: 'flex' }) }} data-top={el.top}>
      {url ? <img src={url} alt={str.xlsx.drawings.chart} style={{ position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }} draggable={false} /> : <div className="de-ph" style={{ width: '100%', height: '100%' }}>{str.xlsx.drawings.chart}</div>}
    </div>
  )
}

function PicView({ el, client, live }: { el: Extract<SlideEl, { t: 'pic' }>; client: DocumentClient; live: boolean }) {
  const url = useMediaUrl(client, el.target, live)
  const str = useStrings()
  // (one for this copy of the picture: several viewers, and thumbnails, are on one page)
  const id = `fx${useId().replace(/:/g, '')}`
  const { box } = el
  let outline = pictureOutline(el, box.w, box.h)
  // Use the same SVG stroke as a cut picture: a CSS outline cannot express the dash lengths.
  if (!outline && el.stroke?.dash) {
    const rect = `M0 0H${box.w}V${box.h}H0Z`
    outline = { areas: [rect], line: rect }
  }
  const style: CSSProperties = { ...boxStyle(box), ...(outline ? {} : { overflow: 'hidden' }), ...shadowCss(el.shadow) }
  const top = el.top
  // a plain rectangle needs only a CSS outline
  const line = el.stroke && cssColor(el.stroke.c)
  if (el.stroke && !outline) style.outline = el.stroke.cmpd ? strokeCss(el.stroke) : `${el.stroke.w}px solid ${line ?? 'transparent'}`
  let img: CSSProperties = { position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }
  // (a cut picture is flipped with its outline, by the box that cuts it)
  const flip = outline ? undefined : flipCss(box)
  if (el.crop) {
    const [l, t, r, b] = el.crop
    const sw = box.w / Math.max(0.01, 1 - l - r)
    const sh = box.h / Math.max(0.01, 1 - t - b)
    // the cropped part is flipped in the frame: about the frame's centre, not the whole picture's
    img = { position: 'absolute', left: -l * sw, top: -t * sh, width: sw, height: sh, ...(flip ? { transformOrigin: `${l * sw + box.w / 2}px ${t * sh + box.h / 2}px` } : {}) }
  }
  if (flip) img.transform = flip
  const levels = pictureLevels(el.fx)
  if (levels) img.filter = `url(#${id})`
  if (el.fx?.alpha !== undefined) img.opacity = el.fx.alpha
  const shown = url && url !== 'unsupported' ? <img src={url} alt="" style={img} draggable={false} /> : null
  return (
    <div className="de-el" style={style} data-top={top}>
      {levels && (
        <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
          <filter id={id} colorInterpolationFilters="sRGB">
            {levels.gray && <feColorMatrix type="matrix" values={`${`${LUMA.join(' ')} 0 0 `.repeat(3)}0 0 0 1 0`} />}
            {levels.levels.map((l, i) => (
              <feComponentTransfer key={i}>
                <feFuncR type="linear" slope={l.slope[0]} intercept={l.intercept[0]} />
                <feFuncG type="linear" slope={l.slope[1]} intercept={l.intercept[1]} />
                <feFuncB type="linear" slope={l.slope[2]} intercept={l.intercept[2]} />
              </feComponentTransfer>
            ))}
          </filter>
        </svg>
      )}
      {/* several areas cut to their union, which only an SVG clip path says */}
      {outline && outline.areas.length > 1 && (
        <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
          <clipPath id={`${id}c`} clipPathUnits="userSpaceOnUse">
            {outline.areas.map((d, i) => (
              <path key={i} d={d} clipRule="evenodd" />
            ))}
          </clipPath>
        </svg>
      )}
      {outline ? (
        <div style={{ position: 'absolute', inset: 0, overflow: 'hidden', clipPath: outline.areas.length > 1 ? `url(#${id}c)` : clipPathOf(outline.areas[0]), transform: flipCss(box) }}>{shown}</div>
      ) : (
        shown
      )}
      {outline && line && (
        <svg width={Math.max(box.w, 1)} height={Math.max(box.h, 1)} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
          {isCompound(el.stroke!.cmpd) ? (
            <CompoundLine d={outline.line} line={el.stroke!} transform={flipPath(box)} />
          ) : (
            <path d={outline.line} transform={flipPath(box)} fill="none" stroke={line} strokeWidth={el.stroke!.w} strokeDasharray={el.stroke!.dash} strokeLinejoin="round" />
          )}
        </svg>
      )}
      {url === 'unsupported' && (
        <div className="de-ph" style={{ width: '100%', height: '100%' }}>
          {str.pptx.imageOf(el.target?.split('.').pop()?.toUpperCase() ?? '')}
        </div>
      )}
      {el.video && <div className="de-ph" style={{ position: 'absolute', right: 8, bottom: 8, padding: '2px 6px', border: 0, background: 'var(--de-tip-bg, rgba(0,0,0,.6))', color: 'var(--de-tip-ink, #fff)' }}>▶ {str.pptx.media}</div>}
    </div>
  )
}

// (a CSS `double` border needs three pixels to show as two lines)
function strokeCss(s: Stroke | undefined) {
  if (!s) return undefined
  let style = 'solid'
  if (s.cmpd) style = 'double'
  else if (s.dash) {
    // Only dot and sysDot have a single dash as long as the gap.
    const pattern = s.dash.split(' ')
    style = pattern.length === 2 && pattern[0] === pattern[1] ? 'dotted' : 'dashed'
  }
  return `${Math.max(s.cmpd ? 3 : 1, s.w)}px ${style} ${cssColor(s.c) ?? 'transparent'}`
}

function CellView({ cell, client, live, h, sid, at, editing }: { cell: TCell; client: DocumentClient; live: boolean; h: number; sid?: number; at: [number, number]; editing?: SlideEditing }) {
  const fill = useFillCss(client, cell.fill, live)
  const own = editing && editing.sid === sid && editing.cell?.[0] === at[0] && editing.cell[1] === at[1]
  return (
    <td
      data-sid={sid !== undefined && cell.text ? sid : undefined}
      data-cell={sid !== undefined && cell.text ? `${at[0]},${at[1]}` : undefined}
      colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
      rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
      style={{ ...(fill ?? {}), borderLeft: strokeCss(cell.bl), borderRight: strokeCss(cell.br), borderTop: strokeCss(cell.bt), borderBottom: strokeCss(cell.bb), height: h }}
    >
      {own ? <TextView text={editing.text} flow edit={editing.edit} /> : cell.text && !cell.text.empty && <TextView text={cell.text} flow />}
    </td>
  )
}

function TableView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'table' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), height: 'auto' }} data-top={el.top}>
      <table className="de-stbl">
        <colgroup>
          {el.cols.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <tbody>
          {el.rows.map((r, ri) => (
            <tr key={ri}>
              {r.cells.map((c, ci) => (c.hidden ? null : <CellView key={ci} cell={c} client={client} live={live} h={r.h} sid={el.sid} at={[ri, ci]} editing={editing} />))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

/**
 * A diagram's drawing: one object, at its frame. What it holds is placed in the space it was laid out for, and has no
 * `data-top` of its own, so a click on any of it is a click on the frame.
 */
export function DiagramView({ el, client, live }: { el: Extract<SlideEl, { t: 'diagram' }>; client: DocumentClient; live: boolean }) {
  const at = fitDiagram(el)
  return (
    <div className="de-el de-dgm" style={boxStyle(el.box)} data-top={el.top}>
      <div style={{ position: 'absolute', left: 0, top: 0, width: el.w, height: el.h, transformOrigin: '0 0', transform: at.k === 1 ? undefined : `translate(${at.x}px, ${at.y}px) scale(${at.k})` }}>
        <Els els={el.els} client={client} live={live} />
      </div>
    </div>
  )
}

/** elements one over the other, each with what a click on it does in a slide show */
function Els({ els, client, live, editing }: { els: SlideEl[]; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  return els.map((el, i) => {
    const view = <ElView key={i} el={el} client={client} live={live} editing={editing} />
    const data = el.action && actionData(el.action)
    // (a box of no size of its own: the element is placed in the slide as before)
    return data ? (
      <div key={i} style={{ display: 'contents' }} {...data}>
        {view}
      </div>
    ) : (
      view
    )
  })
}

function ElView({ el, client, live, editing }: { el: SlideEl; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  switch (el.t) {
    case 'shape':
      return <ShapeView el={el} client={client} live={live} editing={editing} />
    case 'pic':
      return <PicView el={el} client={client} live={live} />
    case 'table':
      return <TableView el={el} client={client} live={live} editing={editing} />
    case 'chart':
      return <ChartView el={el} />
    case 'diagram':
      return <DiagramView el={el} client={client} live={live} />
    case 'placeholder':
      return (
        <div className="de-el de-ph" style={{ ...boxStyle(el.box), display: 'flex' }} data-top={el.top}>
          {el.label}
        </div>
      )
  }
}

export interface SlideViewProps {
  model: SlideModel
  client: DocumentClient
  scale: number
  /** load media (false for far-away thumbnails) */
  live?: boolean
  editing?: SlideEditing
  /** extra layer drawn in slide coordinates (selection handles) */
  overlay?: ReactNode
}

export const SlideView = memo(function SlideView({ model, client, scale, live = true, editing, overlay }: SlideViewProps) {
  const bg = useFillCss(client, model.bg, live)
  const tabs = useTabStops(model, editing?.text)
  return (
    <div ref={tabs} className={model.hidden ? 'de-slide de-hidden-slide' : 'de-slide'} style={{ width: model.w * scale, height: model.h * scale }}>
      <div className="de-slide-inner" style={{ width: model.w, height: model.h, transform: `scale(${scale})`, background: 'var(--de-page, #fff)', ...(bg ?? {}) }}>
        <Els els={model.els} client={client} live={live} editing={editing} />
        {overlay}
      </div>
    </div>
  )
})
