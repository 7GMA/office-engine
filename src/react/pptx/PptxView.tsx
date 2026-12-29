import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import type { Box, PresentationMeta, ShapeKind, ShapeOp, SlideModel, SlideOp } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { claimFocus, useForceUpdate, useIsoLayoutEffect, useLatest, useScroll, useScrollNow, useSize } from '../common/hooks'
import { useDropPictures, useFileOps, useViewer, useSelectAll } from '../common/Slots'
import { slidesToText } from '../file/text'
import { Status } from '../common/Status'
import { PeersAt } from '../PeersAt'
import { ZoomControl, type Zoom } from '../common/ZoomControl'
import { useViewCommands, useControllerObserved } from '../controller'
import { officePicture, PictureError } from '../edit/picture'
import { Toast } from '../common/Dialog'
import { applyPptx, pptxFormat } from '../edit/format'
import type { Sel } from '../edit/rich'
import { getSel } from '../edit/input'
import { plen } from '../edit/rich'
import { copyText } from './viewCopy'
import { PptxEditor } from './PptxEditor'
import { PptxToolbar, type AlignTo, type Arrange, type Rotate, type SlideCmd } from './PptxToolbar'
import { ContextMenu, type MenuItem } from '../common/ContextMenu'
import { linkedSlide, Presenter } from './Presenter'
import { Icon, pickFiles } from '../edit/Toolbar'
import { SlideView, type SlideEditing, caretBeside } from './Slide'
import { takes } from '../../core/pptx/targets'
import { publishLocal, registerHost } from '../../collab/hosts'
import { initialsOf, type CommentThread } from '../../core/comments'
import { useCommentsCtl, useCommentsState, type CommentsCtl, type PendingComment, type PlacedThread } from '../comments/Comments'
import { COMMENT_KEYS } from '../comments/CommentsPanel'
import { formatCount, formatNumber, useStrings } from '../strings'
import { cmd, isApple, keyOf, shortcut } from '../common/keys'

interface SlideCache {
  models: Map<number, SlideModel>
  pending: Map<number, Promise<SlideModel>>
  listeners: Map<number, Set<(m: SlideModel) => void>>
  /** told of every replaced slide, whichever its index */
  edits: Set<(index: number, m: SlideModel) => void>
}

const caches = new WeakMap<DocumentClient, SlideCache>()

function cacheFor(client: DocumentClient): SlideCache {
  let c = caches.get(client)
  if (!c) caches.set(client, (c = { models: new Map(), pending: new Map(), listeners: new Map(), edits: new Set() }))
  return c
}

/** replaces a cached slide (after an edit, here or a collaborator's) and notifies mounted views */
function putSlide(client: DocumentClient, index: number, m: SlideModel) {
  const c = cacheFor(client)
  c.models.set(index, m)
  for (const fn of c.listeners.get(index) ?? []) fn(m)
  for (const fn of c.edits) fn(index, m)
}

/** forget every cached slide (after slides were added / removed / reordered) */
function resetSlides(client: DocumentClient) {
  const c = cacheFor(client)
  c.models.clear()
  c.pending.clear()
}

export function useSlide(client: DocumentClient, index: number): SlideModel | { error: string } | undefined {
  const cache = cacheFor(client)
  const [model, setModel] = useState<SlideModel | { error: string } | undefined>(() => cache.models.get(index))
  useEffect(() => {
    let set = cache.listeners.get(index)
    if (!set) cache.listeners.set(index, (set = new Set()))
    const fn = (m: SlideModel) => setModel(m)
    set.add(fn)
    return () => {
      set!.delete(fn)
    }
  }, [cache, index])
  useEffect(() => {
    const hit = cache.models.get(index)
    if (hit) return setModel(hit)
    let live = true
    let p = cache.pending.get(index)
    if (!p) {
      p = client.call('pptx.slide', index)
      cache.pending.set(index, p)
      p.then((m) => {
        cache.models.set(index, m)
        cache.pending.delete(index)
        if (cache.models.size > 120) cache.models.delete(cache.models.keys().next().value as number)
      }, () => cache.pending.delete(index))
    }
    p.then(
      (m) => live && setModel(m),
      (e) => live && setModel({ error: (e as Error).message }),
    )
    return () => {
      live = false
    }
  }, [client, cache, index])
  return model
}

export function SlideSlot(props: { client: DocumentClient; index: number; meta: PresentationMeta; scale: number; live: boolean; editing?: SlideEditing; overlay?: ReactNode }) {
  const { client, index, meta, scale, live, editing, overlay } = props
  const model = useSlide(client, index)
  if (!model) return <div className="de-slide" style={{ width: meta.w * scale, height: meta.h * scale, background: 'var(--de-page, #fff)' }} />
  if ('error' in model) {
    return (
      <div className="de-slide de-ph" style={{ width: meta.w * scale, height: meta.h * scale, display: 'flex' }}>
        {model.error}
      </div>
    )
  }
  return <SlideView model={model} client={client} scale={scale} live={live} editing={editing} overlay={overlay} />
}

type DragMode = 'move' | 'n' | 's' | 'e' | 'w' | 'ne' | 'nw' | 'se' | 'sw'
const HANDLES: DragMode[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']

function boxOf(model: SlideModel | undefined, top: number): Box | undefined {
  // a group: its own frame, turned as the group is (not the boxes of what it holds, put together)
  const group = model?.groups?.[top]
  if (group) return group
  const els = model?.els.filter((e) => e.top === top) ?? []
  if (!els.length) return undefined
  const x0 = Math.min(...els.map((e) => e.box.x))
  const y0 = Math.min(...els.map((e) => e.box.y))
  const x1 = Math.max(...els.map((e) => e.box.x + e.box.w))
  const y1 = Math.max(...els.map((e) => e.box.y + e.box.h))
  return { x: x0, y: y0, w: x1 - x0, h: y1 - y0, rot: els.length === 1 ? els[0].box.rot : undefined }
}

function resized(b: Box, mode: DragMode, dx: number, dy: number, keep: boolean): Box {
  if (mode === 'move') return { ...b, x: b.x + dx, y: b.y + dy }
  let { x, y, w, h } = b
  if (mode.includes('e')) w += dx
  if (mode.includes('s')) h += dy
  if (mode.includes('w')) {
    x += dx
    w -= dx
  }
  if (mode.includes('n')) {
    y += dy
    h -= dy
  }
  if (keep && mode.length === 2 && b.w && b.h) {
    const k = Math.max(w / b.w, h / b.h)
    const nw = b.w * k
    const nh = b.h * k
    if (mode.includes('w')) x = b.x + b.w - nw
    if (mode.includes('n')) y = b.y + b.h - nh
    w = nw
    h = nh
  }
  return { ...b, x, y, w: Math.max(4, w), h: Math.max(4, h) }
}

function Selection({ box, scale, onHandle }: { box: Box; scale: number; onHandle: (m: DragMode, e: React.MouseEvent) => void }) {
  const hs = 9 / scale
  const pos: Record<DragMode, [number, number]> = { nw: [0, 0], n: [0.5, 0], ne: [1, 0], e: [1, 0.5], se: [1, 1], s: [0.5, 1], sw: [0, 1], w: [0, 0.5], move: [0, 0] }
  return (
    <div className="de-shape-sel" style={{ left: box.x, top: box.y, width: box.w, height: box.h, borderWidth: 1.5 / scale, transform: box.rot ? `rotate(${box.rot}deg)` : undefined }}>
      {HANDLES.map((m) => (
        <div
          key={m}
          className={`de-handle de-h-${m}`}
          style={{ width: hs, height: hs, left: pos[m][0] * box.w - hs / 2, top: pos[m][1] * box.h - hs / 2, borderWidth: 1 / scale }}
          onMouseDown={(e) => {
            e.stopPropagation()
            e.preventDefault()
            onHandle(m, e)
          }}
        />
      ))}
    </div>
  )
}

/** the platform's command key with a click (on a Mac Ctrl+click opens the menu) */
const commandClick = (e: React.MouseEvent) => (isApple() ? e.metaKey : e.ctrlKey || e.metaKey)

/** Ctrl+M: a new slide. (⌘M minimizes the window on a Mac: there it is on Ctrl+M too, as in PowerPoint) */
const newSlideKey = (e: KeyboardEvent | React.KeyboardEvent) => (isApple() ? e.metaKey || e.ctrlKey : cmd(e)) && !e.altKey && !e.shiftKey && keyOf(e) === 'm'

export interface PptxViewProps {
  client: DocumentClient
  onStatus?: (s: string) => void
  initialZoom?: Zoom
  thumbnails?: boolean
}

const PAD = 24
const GAP = 24
const THUMB_W = 188

/** where the slide in view stood: its top, from the top of a view of height `viewH`, for slides `pitch` apart */
interface Kept {
  pitch: number
  viewH: number
  slide: number
  top: number
  /** it was picked: it may stand anywhere in the view, not only where the slide in view is read */
  pinned: boolean
}

/** the scroll position that keeps the slide in view where it is, now that the slides are `pitch` apart */
function keptScroll(was: Kept, pitch: number, slideH: number, viewH: number): number {
  // (of a slide that begins above the view, the part scrolled past stays the same part)
  const top = was.top < 0 ? (was.top * pitch) / was.pitch : was.top
  // in the view, and where it goes on being the slide in view when the reader scrolls on from there
  const [lo, hi] = was.pinned ? [1 - slideH, viewH - 1] : [Math.min(0, viewH / 3 - pitch + 1), Math.max(0, Math.min(viewH / 3, was.slide ? pitch : viewH) - 1)]
  return PAD + was.slide * pitch - Math.max(lo, Math.min(top, hi))
}

export function PptxView({ client, onStatus, initialZoom = 'fit', thumbnails = true }: PptxViewProps) {
  const viewer = useViewer()
  const str = useStrings()
  const meta = client.info.pptx as PresentationMeta
  const editor = useMemo(() => new PptxEditor(client), [client])
  useFileOps({
    flush: () => editor.flush(),
    printable: async () => {
      const m = client.info.pptx as PresentationMeta
      // hidden flags are known once a slide is parsed: filter on the models
      const all = await Promise.all(m.slides.map((s) => client.call('pptx.slide', s.index)))
      const shown = all.filter((s) => !s.hidden)
      const slides = shown.length ? shown : all
      return {
        size: `${m.w}px ${m.h}px`,
        margin: '0',
        node: slides.map((model) => (
          <div key={model.index} className="de-print-page" style={{ width: m.w, height: m.h }}>
            <SlideView model={{ ...model, hidden: false }} client={client} scale={1} />
          </div>
        )),
      }
    },
    text: async () => {
      const m = client.info.pptx as PresentationMeta
      return slidesToText(await Promise.all(m.slides.map((s) => client.call('pptx.slide', s.index))))
    },
    stats: () => {
      const m = client.info.pptx as PresentationMeta
      return [
        [str.pptx.slides, formatCount(str, m.count)],
        [str.pptx.slideSize, str.format.inches(formatNumber(str, +(m.w / 96).toFixed(2)), formatNumber(str, +(m.h / 96).toFixed(2)))],
      ]
    },
  })
  const [rootRef, rootSize] = useSize<HTMLDivElement>()
  const [scrollRef, size] = useSize<HTMLDivElement>()
  const [scrolled, readScroll] = useScrollNow(scrollRef)
  const thumbRef = useRef<HTMLDivElement>(null)
  const thumbScroll = useScroll(thumbRef)
  const [zoom, setZoom] = useState<Zoom>(initialZoom)
  const showThumbs = thumbnails && !viewer.headless && rootSize.w >= 720 && meta.count > 1
  const [, bump] = useForceUpdate()
  const caretAt = useRef<{ x: number; y: number } | null>(null)
  const textRoot = useRef<HTMLDivElement | null>(null)
  const slidesRef = useRef<HTMLDivElement>(null)
  const [selection, setSelected] = useState<{ slide: number; top: number } | null>(null)
  const [drag, setDrag] = useState<{ slide: number; top: number; mode: DragMode; sx: number; sy: number; box: Box; cur: Box; moved: boolean; sid?: number; cell?: [number, number]; px: number; py: number } | null>(null)
  const [slidesVer, setSlidesVer] = useState(0)
  const [presenting, setPresenting] = useState<number | null>(null)
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null)
  const [toast, setToast] = useState<string | null>(null)
  /** shape edits that can be undone */
  // what Undo / Redo can take back and bring back outside a text: shape, text and slide list edits (the worker's count)
  const [hist, setHist] = useState({ undo: 0, redo: 0 })
  const syncHist = useCallback(() => {
    client
      .call('pptx.history')
      .then((h) => !client.closed && setHist((was) => (was.undo === h.undo && was.redo === h.redo ? was : h)))
      .catch(() => undefined)
  }, [client])

  const fitW = size.w ? (size.w - PAD * 2) / meta.w : 1
  const fitH = size.h ? (size.h - PAD * 2) / meta.h : 1
  const fit = Math.max(0.1, Math.min(fitW, Math.max(fitH, fitW * 0.6), 2))
  const scale = zoom === 'fit' ? fit : zoom
  const slideH = meta.h * scale
  const slideW = meta.w * scale
  const pitch = slideH + GAP
  const totalH = PAD * 2 + meta.count * pitch - GAP
  const totalW = Math.max(size.w, slideW + PAD * 2)
  const left = Math.max(PAD, (totalW - slideW) / 2)
  // The slides or the view have another size (the zoom, the window, a panel beside them): the slide in view stays the one
  // in view, where the same scroll position could be another. Worked out in the render that has the new size, so that
  // nothing is done for the slide that would be there otherwise.
  const kept = useRef<Kept | null>(null)
  const from = kept.current && size.h > 0 && (kept.current.pitch !== pitch || kept.current.viewH !== size.h) && kept.current.slide < meta.count ? kept.current : null
  const rescaled = !!from && from.pitch !== pitch
  const scroll = rescaled ? { x: scrolled.x, y: Math.max(0, Math.min(keptScroll(from, pitch, slideH, size.h), totalH - size.h)) } : scrolled
  const first = Math.max(0, Math.floor((scroll.y - PAD) / pitch) - 1)
  const last = Math.min(meta.count - 1, Math.floor((scroll.y + size.h) / pitch) + 1)
  const topOf = (i: number) => PAD + i * pitch - scroll.y
  const shows = (i: number) => i >= 0 && topOf(i) < size.h && topOf(i) + slideH > 0
  // Two slides can be in view at once. Once the user picks one, follow its part through reorders.
  const [activePath, setActivePath] = useState<string>()
  // the slide gone to, or kept through another size, while the view stands where that put it (near the end of the deck
  // it cannot be scrolled to the top)
  const [stood, setStood] = useState<{ path: string; y: number }>()
  const indexOf = (path: string | undefined) => (path ? meta.slides.findIndex((s) => s.path === path) : -1)
  const active = useMemo(() => indexOf(activePath), [activePath, meta.slides]) // eslint-disable-line react-hooks/exhaustive-deps
  const picked = selection?.slide ?? active
  const pinned = viewer.editable && shows(picked) ? picked : stood && Math.abs(stood.y - scroll.y) < 2 ? indexOf(stood.path) : -1
  // else the one a third down the view, or the first that is there whole: where many fit in the view, the third is past it
  const whole = Math.max(0, Math.ceil((scroll.y - PAD) / pitch))
  const third = Math.floor((scroll.y + size.h / 3 - PAD) / pitch)
  const visible = Math.min(meta.count - 1, Math.max(0, topOf(whole) + slideH <= size.h ? Math.min(third, whole) : third))
  const current = from ? from.slide : shows(pinned) ? pinned : visible
  // (what is done to the selected shape is done where the user looks: scrolled away, it is not selected)
  const selected = selection && shows(selection.slide) ? selection : null
  useLayoutEffect(() => {
    const el = scrollRef.current
    if (from && el) {
      // (only then: a view that grows while it is scrolled, as on a phone, is not held back)
      if (rescaled) el.scrollTop = scroll.y
      setStood({ path: meta.slides[from.slide].path, y: el.scrollTop })
      readScroll()
    }
    if (size.h > 0) kept.current = { pitch, viewH: size.h, slide: current, top: topOf(current), pinned: shows(pinned) }
  })

  // thumbnails
  const tScale = (THUMB_W - 46) / meta.w
  const tH = meta.h * tScale
  const tPitch = tH + 14
  const tFirst = Math.max(0, Math.floor(thumbScroll.y / tPitch) - 1)
  const tLast = Math.min(meta.count - 1, Math.floor((thumbScroll.y + size.h) / tPitch) + 1)

  // keep the active thumbnail in view
  useEffect(() => {
    const el = thumbRef.current
    if (!el) return
    const y = 10 + current * tPitch
    if (y < el.scrollTop || y + tH > el.scrollTop + el.clientHeight) el.scrollTop = y - el.clientHeight / 2 + tH / 2
  }, [current, tPitch, tH])

  // ---- editing ----
  // Undo or Redo pressed in a text that has nothing of its own for it: the text is left and the presentation's history
  // goes on, when there is something in it from before the text. (One press after the other, as they were made)
  const past = useRef<Promise<unknown>>(Promise.resolve())
  const pastText = async (redo: boolean) => {
    if (editor.active) {
      await editor.flush().catch(() => undefined)
      if (editor.active) {
        const wrote = editor.wrote
        const h = await client.call('pptx.history')
        const behind = redo ? h.redo : wrote ? await editor.behind() : h.undo
        // (typed on meanwhile: that is what Undo is for now)
        if (editor.typed || !behind) return
        stopEditing()
      }
    }
    await undoShapes(redo)
  }
  useEffect(() => {
    editor.onChange = bump
    // (what is typed is written a moment later: until then it counts as being typed, the room has not heard of it)
    editor.onDirty = () => {
      viewer.setTyping(true)
      viewer.setDirty(true)
    }
    editor.onWritten = () => {
      viewer.setTyping(false)
      // (also what was taken out of the history, see `pptx.forget`)
      syncHist()
    }
    editor.onCellMove = (d, caret, row) => moveCell(d, caret, row)
    editor.onPast = (redo) => void (past.current = past.current.then(() => pastText(redo)).catch((e) => console.error('[office-engine]', e)))
    editor.shape = (slide, sid) => cacheFor(client).models.get(slide)?.els.find((e): e is Extract<typeof e, { t: 'shape' }> => e.t === 'shape' && e.sid === sid)
    editor.onCommitted = (slide, m) => {
      putSlide(client, slide, m)
      syncHist()
    }
    editor.shortcut = (e) => {
      if (cmd(e) && keyOf(e) === 's') {
        void viewer.save()
        return true
      }
      if (newSlideKey(e)) {
        // after the slide of the text, which is written first: Undo takes the slide back, then the text
        const path = meta.slides[editor.slide]?.path
        stopEditing()
        void editor
          .flush()
          .catch(() => undefined)
          .then(() => slideCmd('add', Math.max(0, indexOf(path))))
        return true
      }
      if (e.key === 'Escape') {
        stopEditing()
        return true
      }
      return false
    }
  })
  useEffect(() => () => viewer.setTyping(false), [viewer.setTyping])
  useEffect(() => {
    if (!viewer.editable) stopEditing()
    return () => editor.end()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, viewer.editable])

  // keyboard first: slide navigation and shortcuts work without a click (a focused host page control keeps the focus)
  useEffect(() => void claimFocus(scrollRef.current), []) // eslint-disable-line react-hooks/exhaustive-deps

  // Ctrl/⌘+A: the text being edited, otherwise the rendered slides' text (not the viewer around them)
  useSelectAll(() => {
    const root = slidesRef.current
    if (editor.active) editor.input.selectAll()
    else if (root) getSel(root)?.selectAllChildren(root)
  })

  const stopEditing = () => {
    if (!editor.active) return
    editor.end()
    if (textRoot.current) getSel(textRoot.current)?.removeAllRanges()
    // keep keyboard shortcuts (Del, ⌘D, arrows…) working on the shape that stays selected
    scrollRef.current?.focus({ preventScroll: true })
    bump()
  }

  // ---- collaboration (src/collab) ----
  const stopRef = useRef(stopEditing)
  stopRef.current = stopEditing
  // the slide whose text is edited is no longer drawn (scrolled away, another slide picked in the list): the editing
  // ends, its text written. After the render, not in it: ending it updates the toolbar.
  const editedGone = editor.active && (editor.slide < first || editor.slide > last)
  useEffect(() => {
    if (editedGone) stopRef.current()
  }, [editedGone])
  useEffect(() => registerHost(client, 'pptx', { endEditing: () => stopRef.current(), flushText: () => editor.flush() }), [client, editor])
  // (the comments controller, for what changes the list of slides to tell it)
  const cmRef = useRef<CommentsCtl | null>(null)
  const pitchRef = useRef(pitch)
  pitchRef.current = pitch
  /** the slide looked at, which stays in its place when others add, move or delete one before it */
  const lookedAt = useRef<{ path?: string; index: number }>({ index: 0 })
  lookedAt.current = { path: meta.slides[current]?.path, index: current }
  /** where the view is to be once the new list of slides is drawn (before, it may be too short for it) */
  const stayAt = useRef<number | undefined>(undefined)
  useLayoutEffect(() => {
    const el = scrollRef.current
    if (el && stayAt.current !== undefined) el.scrollTop = stayAt.current
    if (stayAt.current !== undefined) readScroll()
    stayAt.current = undefined
  }, [slidesVer]) // eslint-disable-line react-hooks/exhaustive-deps
  // Others changed the slides. A room tells of it once what was typed here is on again (`Adapter.taskDone`): the box
  // of an open text takes its new text at once.
  useEffect(
    () =>
      client.on('collab:pptx', (r) => {
        if (r.meta) {
          // the text being typed stays with its slide (a collaborator added or moved slides): it is not ended, and the
          // slide keeps its place on the screen. Only when its slide is gone does the editing end.
          const was = editor.slide
          const part = editor.part
          const to = editor.active && part ? meta.slides.findIndex((s) => s.path === part) : -1
          // (and so does the slide looked at, when nothing is typed; is that one gone, the one that takes its place is seen)
          const seen = lookedAt.current
          const now = meta.slides.findIndex((s) => s.path === seen.path)
          const by = to >= 0 ? to - was : now >= 0 ? now - seen.index : 0
          // (the next change may come before this one is drawn)
          if (now >= 0) lookedAt.current = { path: seen.path, index: now }
          // drafts on a slide that is gone are told now, before another slide can take its part's name
          cmRef.current?.changed()
          resetSlides(client)
          setSelected(null)
          // (what was begun on a slide by its number: that number may be another slide's now)
          setCtxMenu(null)
          setDrag(null)
          if (editor.active && to < 0) stopRef.current()
          else if (editor.active) {
            editor.moveSlide(to)
            // (asked for at once: nothing of a later change is in the answer)
            void client
              .call('pptx.slide', to)
              .then((m) => editor.part === part && editor.incoming(m))
              .catch((e) => console.error('[office-engine]', e))
          }
          const el = scrollRef.current
          if (el && by) {
            stayAt.current = (stayAt.current ?? el.scrollTop) + by * pitchRef.current
            el.scrollTop = stayAt.current
          }
          setSlidesVer((v) => v + 1)
        } else if (r.slide !== undefined && r.model) {
          putSlide(client, r.slide, r.model)
          if (editor.active && meta.slides[r.slide]?.path === editor.part) editor.incoming(r.model)
        }
        // (a change of the slide list by anyone empties what can be undone in a room)
        syncHist()
      }),
    [client, syncHist],
  )
  // (which slide it is, too: with one deleted, another is at the same number)
  const onPath = meta.slides[selected?.slide ?? current]?.path
  useEffect(() => publishLocal(client, { slide: selected?.slide ?? current, top: selected?.top }), [client, selected?.slide, selected?.top, current, onPath]) // eslint-disable-line react-hooks/exhaustive-deps

  const editing: SlideEditing | undefined =
    editor.active && editor.text()
      ? {
          sid: editor.sid,
          cell: editor.cell,
          text: editor.text()!,
          edit: {
            root: (el) => {
              textRoot.current = el
              if (el) editor.input.attach(el)
              // drawn again on its own (its slide read again after the slide list changed): the caret is put back
              if (el && editor.pendingSel) queueMicrotask(bump)
            },
          },
        }
      : undefined

  useIsoLayoutEffect(() => {
    const root = textRoot.current
    if (!editor.active || !root) return
    if (caretAt.current) {
      const { x, y } = caretAt.current
      caretAt.current = null
      root.focus({ preventScroll: true })
      const d = root.ownerDocument as Document & { caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null }
      const pos = d.caretPositionFromPoint?.(x, y)
      const range = pos ? null : d.caretRangeFromPoint?.(x, y)
      const node = pos?.offsetNode ?? range?.startContainer
      const off = pos?.offset ?? range?.startOffset ?? 0
      const s = getSel(root)
      if (node && root.contains(node)) s?.collapse(node, off)
      else {
        s?.selectAllChildren(root)
        s?.collapseToEnd()
      }
      const atom = (node?.nodeType === 1 ? (node as Element) : node?.parentElement)?.closest('[data-obj]')
      if (atom && root.contains(atom)) caretBeside(atom, x)
      editor.input.lastSel = editor.input.readSel()
      return
    }
    const sel = editor.pendingSel
    if (sel) {
      editor.pendingSel = null
      const noRefocus = editor.pendingNoRefocus
      editor.pendingNoRefocus = false
      editor.input.restore(sel, noRefocus ? 'preserve' : true)
    }
  })

  const modelOf = (i: number) => cacheFor(client).models.get(i)

  const beginText = (index: number, sid: number, x: number, y: number, cell?: [number, number]) => {
    const el = modelOf(index)?.els.find((e) => (cell ? e.t === 'table' : e.t === 'shape') && 'sid' in e && e.sid === sid)
    const text = el?.t === 'table' ? (cell ? el.rows[cell[0]]?.cells[cell[1]]?.text : undefined) : el?.t === 'shape' ? el.text : undefined
    if (!el || !text) return
    editor.begin(index, sid, text, cell, el.box)
    caretAt.current = { x, y }
    bump()
  }

  /** Tab / Shift+Tab in a table cell: the next / previous cell that holds text (no row is added past the last one) */
  const moveCell = (d: 1 | -1, caret: 'start' | 'end', row?: boolean) => {
    const { slide, sid, cell } = editor
    const t = modelOf(slide)?.els.find((e) => e.t === 'table' && e.sid === sid)
    if (!cell || t?.t !== 'table') return
    let to: [number, number] | undefined
    if (row) {
      // (the cell that covers the column of this one, past its own rows)
      const at = d > 0 ? cell[0] + Math.max(1, t.rows[cell[0]].cells[cell[1]].rowSpan) : cell[0] - 1
      for (let r = at; r >= 0 && !to && t.rows[at]; r--) {
        for (let c = cell[1]; c >= 0 && !to; c--) {
          const x = t.rows[r].cells[c]
          if (x && !x.hidden && x.text && r + Math.max(1, x.rowSpan) > at && c + Math.max(1, x.colSpan) > cell[1]) to = [r, c]
        }
      }
    } else {
      const all: [number, number][] = []
      t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.text && !c.hidden && all.push([ri, ci])))
      to = all[all.findIndex((x) => x[0] === cell[0] && x[1] === cell[1]) + d]
    }
    if (!to) return
    beginText(slide, sid, 0, 0, to)
    caretAt.current = null
    const k = caret === 'end' ? editor.paras.length - 1 : 0
    const at = { pa: String(k), o: caret === 'end' ? plen(editor.paras[k].runs) : 0 }
    editor.pendingSel = { a: at, f: at }
  }

  const activateSlide = (index: number) => {
    stopEditing()
    setSelected(null)
    setActivePath(meta.slides[index]?.path)
  }

  const onSlideMouseDown = (index: number, e: React.MouseEvent) => {
    if (!viewer.editable || e.button !== 0) return
    const t = e.target as HTMLElement
    if (editor.active && textRoot.current?.contains(t)) return
    // (with the command key a link is followed, not edited: see `followLink`)
    if (commandClick(e) && t.closest('[data-act]')) return e.preventDefault()
    const topEl = t.closest('[data-top]') as HTMLElement | null
    const top = topEl ? Number(topEl.dataset.top) : NaN
    activateSlide(index)
    if (!topEl || Number.isNaN(top)) return
    e.preventDefault()
    scrollRef.current?.focus({ preventScroll: true })
    const box = boxOf(modelOf(index), top)
    setSelected({ slide: index, top })
    if (!box) return
    const sidEl = t.closest('[data-sid]') as HTMLElement | null
    const cellAt = sidEl?.dataset.cell?.split(',').map(Number)
    setDrag({ slide: index, top, mode: 'move', sx: e.clientX, sy: e.clientY, box, cur: box, moved: false, sid: sidEl ? Number(sidEl.dataset.sid) : undefined, cell: cellAt?.length === 2 ? [cellAt[0], cellAt[1]] : undefined, px: e.clientX, py: e.clientY })
  }

  /** how high the text of each row of table `top` is with the table `width` px wide: what no resize makes a row lower than */
  const rowFloors = (slide: number, top: number, width: number): number[] | undefined => {
    const el = modelOf(slide)?.els.find((e) => e.top === top)
    const table = slidesRef.current?.querySelector<HTMLTableElement>(`[data-slide="${slide + 1}"] .de-el[data-top="${top}"] > table.de-stbl`)
    const total = el?.t === 'table' ? el.cols.reduce((a, b) => a + b, 0) : 0
    if (el?.t !== 'table' || !table || !total) return undefined
    // (a copy of the table at the new width, its rows as low as their text lets them be: measured and gone at once)
    const copy = table.cloneNode(true) as HTMLTableElement
    Object.assign(copy.style, { visibility: 'hidden', position: 'absolute', left: '0', top: '0', width: `${width}px` })
    copy.querySelectorAll<HTMLElement>(':scope > colgroup > col').forEach((c, i) => (c.style.width = `${(el.cols[i] * width) / total}px`))
    copy.querySelectorAll('td').forEach((td) => (td.style.height = '0'))
    table.parentElement!.appendChild(copy)
    const out = Array.from(copy.rows, (tr, i) => {
      // (an empty cell draws nothing: it is as high as the line that would be typed in it)
      const empty = el.rows[i].cells.map((c) => (!c.hidden && c.rowSpan === 1 && c.text?.empty ? (c.text.paras[0]?.endSz ?? 18) * 1.6 + c.text.ins[1] + c.text.ins[3] : 0))
      return Math.max(tr.offsetHeight, ...empty)
    })
    copy.remove()
    return out
  }

  // the slide a link was last followed from: what "last viewed" goes back to
  const linkedFrom = useRef<string>(undefined)
  /**
   * A click on a link of slide `index` does in the view what it does in the show: a plain click where the slides are
   * read, with Ctrl/⌘ where they are edited. (A link on text to an address is the browser's own.)
   */
  const followLink = (index: number, e: React.MouseEvent) => {
    const t = e.target as HTMLElement
    const hit = t.closest<HTMLElement>('[data-act]')
    if (!hit || t.closest('a[href]') || (viewer.editable && !commandClick(e))) return
    // (a drag that selected text is no click on the link)
    if (!viewer.editable && getSel(e.currentTarget)?.isCollapsed === false) return
    const { show, jump, href } = hit.dataset
    if (href) return void window.open(href, '_blank', 'noopener,noreferrer')
    const to = linkedSlide(meta, show, jump === undefined ? -1 : Number(jump), index, indexOf(linkedFrom.current))
    if (to === undefined || to < 0) return
    linkedFrom.current = meta.slides[index]?.path
    go(to)
  }
  /** says where a link to a slide leads, once the pointer is on it */
  const nameLink = (index: number, e: React.MouseEvent) => {
    const hit = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')
    if (!hit || hit.dataset.href) return
    const { show, jump } = hit.dataset
    const to = linkedSlide(meta, show, jump === undefined ? -1 : Number(jump), index, indexOf(linkedFrom.current))
    if (to === undefined || to < 0) hit.removeAttribute('title')
    else hit.title = str.pptx.slideNumber(meta.firstNumber + to, str.locale)
  }

  const runShapes = async (slide: number, ops: ShapeOp[], selectNew = false) => {
    const were = new Set(selectNew ? modelOf(slide)?.els.map((x) => x.top) : [])
    try {
      const m = await client.call('pptx.shapes', slide, ops)
      putSlide(client, slide, m)
      viewer.setDirty(true)
      syncHist()
      if (selectNew) {
        // (the one that was not there: the number of a new shape may be any)
        const made = m.els.filter((x) => x.top !== undefined && !were.has(x.top)).at(-1)
        setActivePath(meta.slides[slide]?.path)
        setSelected(made ? { slide, top: made.top! } : null)
      }
      return m
    } catch (err) {
      console.error('[office-engine]', err)
    }
  }

  useEffect(() => {
    if (!drag) return
    const move = (e: MouseEvent) => {
      const dx = (e.clientX - drag.sx) / scale
      const dy = (e.clientY - drag.sy) / scale
      const moved = drag.moved || Math.abs(e.clientX - drag.sx) + Math.abs(e.clientY - drag.sy) > 3
      setDrag({ ...drag, moved, cur: moved ? resized(drag.box, drag.mode, dx, dy, e.shiftKey) : drag.box })
    }
    const up = () => {
      const d = drag
      setDrag(null)
      if (d.moved) {
        const rows = d.mode === 'move' ? undefined : rowFloors(d.slide, d.top, d.cur.w)
        void runShapes(d.slide, [{ op: 'xfrm', top: d.top, box: d.cur, ...(rows ? { rows } : {}) }])
      }
      // a click on text edits it (Esc then selects the whole shape, like PowerPoint)
      else if (d.mode === 'move' && d.sid !== undefined) beginText(d.slide, d.sid, d.px, d.py, d.cell)
    }
    // Escape puts the shape back (with Shift too, which keeps the proportions of a resize). In capture and no further:
    // it is not also the key that lets the selection go, ends a text or closes a dialog the viewer is in
    const key = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || e.ctrlKey || e.metaKey || e.altKey) return
      e.preventDefault()
      e.stopPropagation()
      setDrag(null)
    }
    window.addEventListener('mousemove', move)
    window.addEventListener('mouseup', up, { once: true })
    window.addEventListener('keydown', key, true)
    return () => {
      window.removeEventListener('mousemove', move)
      window.removeEventListener('mouseup', up)
      window.removeEventListener('keydown', key, true)
    }
  })

  // (a picker answers later: the presentation may be read-only by then)
  const editableNow = useLatest(viewer.editable)
  /** `dropped`: a picture given as it is, and where on the slide its middle goes (else one is picked, in the middle) */
  const insert = async (kind: ShapeKind, at?: number, dropped?: { file: File; to?: { x: number; y: number } }) => {
    let slide = at ?? selected?.slide ?? current
    // (a picture is picked and read meanwhile: the slide is told by its part, wherever it is by then)
    const path = meta.slides[slide]?.path
    const w = kind === 'text' ? meta.w * 0.4 : kind === 'line' ? meta.w * 0.25 : meta.w * 0.2
    const h = kind === 'text' ? meta.h * 0.1 : kind === 'line' ? 1 : meta.w * 0.2
    let box: Box = { x: (meta.w - w) / 2, y: (meta.h - h) / 2, w, h }
    let rid: string | undefined
    if (kind === 'image') {
      const f = dropped?.file ?? (await pickFiles('image/*', false))[0]
      if (!f || !editableNow.current) return
      // (one that cannot be put in is said, and the others of a drop go on)
      const picture = await officePicture(f, client.info).then(
        async (p) => {
          if (!editableNow.current || (slide = indexOf(path)) < 0) return null
          return { ...p, rid: await client.call('pptx.image', slide, p.bytes, p.ext, p.svg) }
        },
      ).catch((e) => {
        console.warn('[office-engine] picture not inserted', e)
        setToast(str.edit.pictureRefused(e instanceof PictureError ? e.format : (f.type.split('/')[1] || 'unknown').toUpperCase()))
        return null
      })
      if (!picture) return
      rid = picture.rid
      const dims = picture.size ?? (await new Promise<{ w: number; h: number }>((res) => {
        const img = new Image()
        const url = URL.createObjectURL(f)
        // (the address holds the picture's bytes until it is let go: once its size is read)
        img.onload = () => (URL.revokeObjectURL(url), res({ w: img.naturalWidth, h: img.naturalHeight }))
        img.onerror = () => (URL.revokeObjectURL(url), res({ w: 400, h: 300 }))
        img.src = url
      }))
      // (its size on paper, as PowerPoint takes it, fitted to the slide)
      const k = Math.min(1, meta.w / dims.w, meta.h / dims.h)
      const [bw, bh] = [dims.w * k, dims.h * k]
      const to = dropped?.to
      // (kept on the slide, whole)
      const x = to ? Math.max(0, Math.min(to.x - bw / 2, meta.w - bw)) : (meta.w - bw) / 2
      const y = to ? Math.max(0, Math.min(to.y - bh / 2, meta.h - bh)) : (meta.h - bh) / 2
      box = { x, y, w: bw, h: bh }
      if ((slide = indexOf(path)) < 0) return
    }
    const m = await runShapes(slide, [{ op: 'insert', kind, box, rid, text: kind === 'text' ? 'Text' : undefined }], true)
    // the new shape is selected: arrow keys, Delete, ⌘D act on it right away
    scrollRef.current?.focus({ preventScroll: true })
    if (m && kind === 'text') {
      const el = m.els[m.els.length - 1]
      if (el?.t === 'shape' && el.sid !== undefined && el.text) {
        editor.begin(slide, el.sid, el.text, undefined, el.box)
        // the keyboard goes into the new box, its sample text selected: what is typed next replaces it
        const k = editor.paras.length - 1
        editor.pendingSel = { a: { pa: '0', o: 0 }, f: { pa: String(k), o: plen(editor.paras[k].runs) } }
        bump()
      }
    }
  }

  /** pictures dropped on the view: on the slide under the point, else on the one in view; each a step off the last */
  const dropPictures = async (files: File[], at: { x: number; y: number }) => {
    const frame = Array.from(slidesRef.current?.querySelectorAll<HTMLElement>('[data-slide]') ?? []).find((el) => {
      const r = el.getBoundingClientRect()
      return at.x >= r.left && at.x <= r.right && at.y >= r.top && at.y <= r.bottom
    })
    const slide = frame ? Number(frame.dataset.slide) - 1 : current
    const r = frame?.getBoundingClientRect()
    stopEditing()
    const path = meta.slides[slide]?.path
    for (const [i, file] of files.entries()) if (indexOf(path) >= 0) await insert('image', indexOf(path), { file, to: r && { x: (at.x - r.left) / scale + i * 16, y: (at.y - r.top) / scale + i * 16 } })
  }
  useDropPictures(viewer.editable ? dropPictures : undefined)
  useEffect(() => {
    if (!viewer.editable) setCtxMenu(null)
  }, [viewer.editable])

  const slideAction = async (op: SlideOp, goTo?: number) => {
    stopEditing()
    setSelected(null)
    // text typed a moment ago is written first: it is the older edit, and is written by the number its slide has now.
    // Refused, it waits to be sent again: until it is written or given up the slides keep their numbers.
    try {
      await editor.flush()
    } catch (err) {
      console.error('[office-engine] slides not changed: text not written', err)
      return
    }
    const next = await client.call('pptx.slides', op)
    Object.assign(meta, next)
    cmRef.current?.changed()
    resetSlides(client)
    viewer.setDirty(true)
    // the slide list changes go through the same undo as shape edits
    syncHist()
    goNext.current = goTo
    setSlidesVer((v) => v + 1)
  }
  // (once the new list is drawn: before, the view cannot be scrolled to a slide added at the end)
  const goNext = useRef<number>(undefined)
  useLayoutEffect(() => {
    const to = goNext.current
    goNext.current = undefined
    if (to !== undefined) go(to)
  }, [slidesVer]) // eslint-disable-line react-hooks/exhaustive-deps

  const undoShapes = async (redo: boolean) => {
    // text typed a moment ago is written first: it is the newest edit
    await editor.flush().catch(() => undefined)
    const r = await client.call('pptx.undo', redo)
    syncHist()
    if (!r) return
    if (r.meta) {
      // the slide list changed: every slide is read again
      stopEditing()
      Object.assign(meta, r.meta)
      cmRef.current?.changed()
      resetSlides(client)
      setSlidesVer((v) => v + 1)
    }
    putSlide(client, r.index, r.model)
    viewer.setDirty(true)
    // the selection stays while its slide and its shape do: the arrow keys go on moving it
    const was = selRef.current
    const keep = !r.meta && was?.slide === r.index && r.model.els.some((e) => e.top === was.top) ? was : null
    if (keep && shows(r.index)) return
    setSelected(null)
    go(r.index)
    if (keep) setSelected(keep)
  }

  const slideCmd = (kind: SlideCmd, i = current) => {
    if (kind === 'add') void slideAction({ op: 'add', after: i }, i + 1)
    else if (kind === 'duplicate') void slideAction({ op: 'duplicate', index: i }, i + 1)
    else if (kind === 'delete') void slideAction({ op: 'delete', index: i }, Math.max(0, i - 1))
    else if (kind === 'up') i > 0 && void slideAction({ op: 'move', from: i, to: i - 1 }, i - 1)
    else if (kind === 'down') i < meta.count - 1 && void slideAction({ op: 'move', from: i, to: i + 1 }, i + 1)
    else if (kind === 'hide') void slideAction({ op: 'hide', index: i, hidden: !modelOf(i)?.hidden }, i)
  }

  const elOf = (sel: { slide: number; top: number } | null) => (sel ? modelOf(sel.slide)?.els.find((x) => x.top === sel.top) : undefined)
  // menus act on the shape that was right-clicked even before React re-renders
  const selRef = useRef(selected)
  selRef.current = selected
  /** what the commands can do with the selected element */
  const can = (sel: { slide: number; top: number }) => takes(modelOf(sel.slide), sel.top)
  const shapeCmd = {
    arrange: (to: Arrange) => {
      const selected = selRef.current
      if (selected) void runShapes(selected.slide, [{ op: 'order', top: selected.top, to }])
    },
    duplicate: () => {
      const selected = selRef.current
      if (selected) void runShapes(selected.slide, [{ op: 'duplicate', top: selected.top }], true)
    },
    remove: () => {
      const selected = selRef.current
      if (selected) void runShapes(selected.slide, [{ op: 'delete', top: selected.top }])
      setSelected(null)
    },
    rotate: (k: Rotate) => {
      const selected = selRef.current
      const model = selected ? modelOf(selected.slide) : undefined
      const box = selected && boxOf(model, selected.top)
      if (!selected || !box || !can(selected).turn) return
      // a group's flips are its own (its frame has them), a single element's are in its box: not those of what a group holds
      const own = model?.groups?.[selected.top] ?? elOf(selected)?.box
      const b: Box = { ...box, flipH: own?.flipH, flipV: own?.flipV }
      if (k === 'cw') b.rot = (b.rot ?? 0) + 90
      else if (k === 'ccw') b.rot = (b.rot ?? 0) - 90
      else if (k === 'flipH') b.flipH = !b.flipH
      else b.flipV = !b.flipV
      void runShapes(selected.slide, [{ op: 'xfrm', top: selected.top, box: b }])
    },
    align: (k: AlignTo | 'both') => {
      const selected = selRef.current
      const box = selected && boxOf(modelOf(selected.slide), selected.top)
      if (!selected || !box) return
      const b = { ...box }
      // align the visible (rotated) extent
      const r = ((box.rot ?? 0) * Math.PI) / 180
      const vw = Math.abs(box.w * Math.cos(r)) + Math.abs(box.h * Math.sin(r))
      const vh = Math.abs(box.w * Math.sin(r)) + Math.abs(box.h * Math.cos(r))
      const dx = (vw - box.w) / 2
      const dy = (vh - box.h) / 2
      if (k === 'left') b.x = dx
      else if (k === 'center' || k === 'both') b.x = (meta.w - b.w) / 2
      else if (k === 'right') b.x = meta.w - b.w - dx
      else if (k === 'top') b.y = dy
      else if (k === 'middle') b.y = (meta.h - b.h) / 2
      else if (k === 'bottom') b.y = meta.h - b.h - dy
      if (k === 'both') b.y = (meta.h - b.h) / 2
      void runShapes(selected.slide, [{ op: 'xfrm', top: selected.top, box: b }])
    },
    anchor: (a: 't' | 'ctr' | 'b') => {
      if (editor.active && editor.body) {
        if (a === editor.body.anchor) return
        editor.body = { ...editor.body, anchor: a }
        const [slide, sid, cell] = [editor.slide, editor.sid, editor.cell]
        const part = editor.part
        editor.apart(() => {
          const at = part ? meta.slides.findIndex((s) => s.path === part) : slide
          return at < 0 ? undefined : runShapes(at, [{ op: 'anchor', sid, anchor: a, ...(cell ? { cell } : {}) }])
        })
        bump()
        return
      }
      const selected = selRef.current
      // (of a group every text box it holds, in one step)
      const sids = selected ? can(selected).texts : []
      if (selected && sids.length) void runShapes(selected.slide, sids.map((sid) => ({ op: 'anchor', sid, anchor: a })))
    },
  }

  const shapeMenu = (): MenuItem[] => [
    ...(cm?.canComment ? [{ label: str.edit.comment, icon: 'commentAdd', hint: COMMENT_KEYS, run: () => cm.start() } as MenuItem] : []),
    { label: str.pptx.duplicate, icon: 'copy', hint: shortcut('mod+d'), run: shapeCmd.duplicate, sep: !!cm?.canComment },
    { label: str.common.delete, icon: 'trash', hint: str.edit.delKey, run: shapeCmd.remove },
    { label: str.pptx.front, icon: 'front', hint: shortcut('mod+shift+↑'), sep: true, run: () => shapeCmd.arrange('front') },
    { label: str.pptx.forward, hint: shortcut('mod+↑'), run: () => shapeCmd.arrange('forward') },
    { label: str.pptx.backward, hint: shortcut('mod+↓'), run: () => shapeCmd.arrange('backward') },
    { label: str.pptx.back, icon: 'back', hint: shortcut('mod+shift+↓'), run: () => shapeCmd.arrange('back') },
    ...(selRef.current && can(selRef.current).turn
      ? ([
          { label: str.pptx.cw, icon: 'rotate', sep: true, run: () => shapeCmd.rotate('cw') },
          { label: str.pptx.ccw, icon: 'rotateCcw', run: () => shapeCmd.rotate('ccw') },
          { label: str.pptx.flipH, icon: 'flipH', run: () => shapeCmd.rotate('flipH') },
          { label: str.pptx.flipV, icon: 'flipV', run: () => shapeCmd.rotate('flipV') },
        ] as MenuItem[])
      : []),
    { label: str.pptx.centerOnSlide, icon: 'alignObj', sep: true, run: () => shapeCmd.align('both') },
  ]
  const slideMenu = (i: number, at?: { x: number; y: number }): MenuItem[] => [
    ...(cm?.canComment ? [{ label: str.edit.comment, icon: 'commentAdd', hint: COMMENT_KEYS, run: () => cm.start((at && commentAt(i, at.x, at.y)) || undefined) } as MenuItem] : []),
    { label: str.pptx.newSlide, icon: 'slideAdd', hint: shortcut('ctrl+m'), run: () => slideCmd('add', i), sep: !!cm?.canComment },
    { label: str.pptx.duplicateSlide, icon: 'copy', run: () => slideCmd('duplicate', i) },
    { label: str.pptx.deleteSlide, icon: 'trash', run: () => slideCmd('delete', i), disabled: meta.count <= 1 },
    { label: modelOf(i)?.hidden ? str.pptx.showSlide : str.pptx.hideSlide, icon: 'hide', run: () => slideCmd('hide', i) },
    { label: str.pptx.moveUp, icon: 'up', sep: true, run: () => slideCmd('up', i), disabled: i === 0 },
    { label: str.pptx.moveDown, icon: 'down', run: () => slideCmd('down', i), disabled: i >= meta.count - 1 },
    { label: str.pptx.insertTextBox, icon: 'textbox', sep: true, run: () => void insert('text', i) },
    { label: str.edit.imageMenu, icon: 'image', run: () => void insert('image', i) },
    { label: str.pptx.presentFrom, icon: 'play', sep: true, run: () => setPresenting(i) },
  ]

  const onShapeKey = (e: React.KeyboardEvent) => {
    if (!selected || editor.active || !viewer.editable) return false
    const box = boxOf(modelOf(selected.slide), selected.top)
    const step = e.shiftKey ? 10 : 1
    const nudge: Record<string, [number, number]> = { ArrowUp: [0, -step], ArrowDown: [0, step], ArrowLeft: [-step, 0], ArrowRight: [step, 0] }
    const mod = e.metaKey || e.ctrlKey
    if (cmd(e) && keyOf(e) === 'd') shapeCmd.duplicate()
    else if (mod && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) shapeCmd.arrange(e.key === 'ArrowUp' ? (e.shiftKey ? 'front' : 'forward') : e.shiftKey ? 'back' : 'backward')
    else if (e.key === 'Delete' || e.key === 'Backspace') {
      void runShapes(selected.slide, [{ op: 'delete', top: selected.top }])
      setSelected(null)
    } else if (nudge[e.key] && box) void runShapes(selected.slide, [{ op: 'xfrm', top: selected.top, box: { ...box, x: box.x + nudge[e.key][0], y: box.y + nudge[e.key][1] } }])
    else if (e.key === 'Escape') setSelected(null)
    else return false
    e.preventDefault()
    return true
  }

  const go = (i: number) => {
    const index = Math.max(0, Math.min(meta.count - 1, i))
    if (viewer.editable) activateSlide(index)
    const el = scrollRef.current
    if (!el) return
    el.scrollTop = PAD + index * pitch - Math.max(0, (size.h - slideH) / 2)
    setStood({ path: meta.slides[index].path, y: el.scrollTop })
    // (another size set in the same moment keeps this slide, not the one before)
    if (kept.current) kept.current = { ...kept.current, slide: index, top: PAD + index * pitch - el.scrollTop, pinned: true }
  }

  // ---- controller: zoom, slide, the slides as the outline, undo, slideshow ----
  const { ctl, headless } = viewer
  // slide titles for the outline, read only while a host reads the controller: from the slides' XML in one call
  // once the first slides are shown, then from each slide model an edit puts in the cache
  const observed = useControllerObserved(ctl)
  const [titles, setTitles] = useState<string[]>([])
  // titles edited while the scan reads the file: newer than what it reads, so they win over its answer
  const editedDuringScan = useRef(new Map<number, string>())
  useEffect(() => {
    if (!observed) return
    let live = true
    const timer = setTimeout(() => {
      editedDuringScan.current.clear()
      client
        .call('pptx.titles')
        .then((t) => {
          if (!live) return
          const merged = [...t]
          for (const [i, title] of editedDuringScan.current) if (i < merged.length) merged[i] = title
          setTitles(merged)
        })
        .catch(() => {})
    }, 800)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [observed, client, meta.count, slidesVer])
  useEffect(() => {
    if (!observed) return
    const edits = cacheFor(client).edits
    const on = (i: number, m: SlideModel) => {
      editedDuringScan.current.set(i, m.title ?? '')
      setTitles((t) => (t[i] === (m.title ?? '') ? t : Object.assign([...t], { [i]: m.title ?? '' })))
    }
    edits.add(on)
    return () => {
      edits.delete(on)
    }
  }, [observed, client])
  useEffect(() => {
    ctl?.update({ zoom: { value: zoom, effective: scale } })
  }, [ctl, zoom, scale])
  useEffect(() => {
    ctl?.update({
      page: { current: current + 1, count: meta.count },
      outline: { kind: 'slides', items: Array.from({ length: meta.count }, (_, i) => ({ id: String(i), title: titles[i] || `${str.pptx.slide} ${meta.firstNumber + i}`, level: 0, current: i === current })) },
    })
  }, [ctl, current, meta.count, titles, str])
  // as the toolbar's buttons: while there is an edit to take back / bring back, or text is being edited (which has its own steps)
  useEffect(() => {
    ctl?.update({ canUndo: viewer.editable && (hist.undo > 0 || editor.active), canRedo: viewer.editable && (hist.redo > 0 || editor.active) })
  })
  const publishedSelection = useRef<Sel | null>(null)
  const publishFormat = useViewCommands(ctl, {
    setZoom,
    goto: (id) => go(Number(id)),
    gotoPage: (n) => go(n - 1),
    undo: () => viewer.editable && (editor.active ? editor.undo() : void undoShapes(false)),
    redo: () => viewer.editable && (editor.active ? editor.redo() : void undoShapes(true)),
    present: () => setPresenting(current),
    format: (c) => {
      const sel = publishedSelection.current
      if (viewer.editable && editor.active && sel) editor.input.withFormatSelection(sel, () => applyPptx(editor, c))
    },
  })
  // formatting reaches text being edited; a shape that is only selected has none
  useEffect(() => {
    if (!ctl) return
    if (!viewer.editable) return publishFormat(null)
    const off = editor.subscribeState((s) => {
      const sel = s && editor.input.formatSelection()
      publishedSelection.current = sel
      const current = sel && editor.state(sel)
      publishFormat(current ? pptxFormat(current) : null)
    })
    return () => {
      off()
      publishedSelection.current = null
      publishFormat(null)
    }
  }, [ctl, editor, viewer.editable, publishFormat])

  // ---- comments: a thread points at a point of a slide ----
  const cm = useCommentsCtl()
  cmRef.current = cm
  const cmState = useCommentsState(cm)
  const commentAt = (i: number, x: number, y: number): PendingComment | null => {
    const s = meta.slides[i]
    if (!s) return null
    return { quote: (cm?.t ?? str).pptx.slideNumber(meta.firstNumber + i, (cm?.t ?? str).locale), at: { slide: s.path, x: Math.max(0, Math.min(meta.w - 1, x)), y: Math.max(0, Math.min(meta.h - 1, y)) } }
  }
  const cmLive = useRef({ selected, current, go })
  cmLive.current = { selected, current, go }
  useEffect(() => {
    if (!cm) return
    const slideOf = (t: CommentThread) => {
      const a = t.root.at
      const i = a && 'slide' in a ? meta.slides.findIndex((s) => s.path === a.slide) : -1
      return i >= 0 ? { i, a: a as { slide: string; x: number; y: number } } : null
    }
    cm.setHost({
      kind: 'pptx',
      hint: () => cm.t.pptx.commentHint,
      pending: () => {
        const { selected, current } = cmLive.current
        // the selected shape's top right corner, else the slide's top left
        const box = selected ? boxOf(modelOf(selected.slide), selected.top) : undefined
        return box && selected ? commentAt(selected.slide, box.x + box.w, box.y + 28) : commentAt(current, 24, 40)
      },
      placed: (threads) => {
        const out: (PlacedThread & { k: number[] })[] = []
        for (const t of threads) {
          const x = slideOf(t)
          if (x) out.push({ ...t, quote: cm.t.pptx.slideNumber(meta.firstNumber + x.i, cm.t.locale), k: [x.i, x.a.y, x.a.x] })
        }
        return out.sort((a, b) => a.k[0] - b.k[0] || a.k[1] - b.k[1] || a.k[2] - b.k[2])
      },
      locate: (drafts) => drafts.map((p) => {
        const a = p.at
        const i = a && 'slide' in a ? meta.slides.findIndex((s) => s.path === a.slide) : -1
        return i >= 0 ? { quote: cm.t.pptx.slideNumber(meta.firstNumber + i, cm.t.locale), at: a } : null
      }),
      reveal: (id) => {
        const t = cm.threads().find((x) => x.root.id === id)
        const x = t && slideOf(t)
        if (x) cmLive.current.go(x.i)
      },
    })
    return () => cm.setHost(null)
  }, [cm, meta, slidesVer]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => cm?.touch(), [cm, slidesVer, meta.count])
  const pins = useMemo(() => {
    const out = new Map<string, { id: string; x: number; y: number; who: string; n: number }[]>()
    if (!cm) return out
    for (const t of cm.threads()) {
      const a = t.root.at
      if (!a || !('slide' in a) || (t.root.done && t.root.id !== cmState.active)) continue
      let list = out.get(a.slide)
      if (!list) out.set(a.slide, (list = []))
      list.push({ id: t.root.id, x: a.x, y: a.y, who: t.root.author.initials ?? initialsOf(t.root.author.name), n: t.replies.length })
    }
    return out
  }, [cm, cmState])

  // ---- slideshow keys ----
  // when the show ends the editor is on the slide last shown. The view is still the size the full screen gave it at that
  // moment and takes its own back a little later, so the slide is gone to again while the sizes settle
  const shownLast = useRef<{ slide: number; until: number } | null>(null)
  const endShow = (slide: number) => {
    shownLast.current = { slide, until: performance.now() + 1000 }
    setPresenting(null)
    setSelected(null)
  }
  useEffect(() => {
    const to = shownLast.current
    if (presenting !== null || !to || performance.now() > to.until) return
    go(to.slide)
  }, [presenting, pitch, size.h]) // eslint-disable-line react-hooks/exhaustive-deps
  // the keyboard comes back to the slides when the show ends (left on the page, the next F5 would be the browser's)
  const wasPresenting = useRef(false)
  useEffect(() => {
    if (presenting === null && wasPresenting.current) scrollRef.current?.focus({ preventScroll: true })
    wasPresenting.current = presenting !== null
  }, [presenting]) // eslint-disable-line react-hooks/exhaustive-deps
  // F5 from the first slide, Shift+F5 from the current one, wherever the focus is in the viewer (its bar, a toolbar
  // button, a text being typed): in capture, so that the browser never reloads the page on it
  const onF5 = useRef<(e: KeyboardEvent) => void>(undefined)
  onF5.current = (e) => {
    // (with Ctrl, Cmd or Alt the key is the browser's: Ctrl+F5 reloads the page)
    if (e.key !== 'F5' || e.ctrlKey || e.metaKey || e.altKey) return
    e.preventDefault()
    // (a dialog of the viewer keeps the keyboard: no show starts over it)
    if (presenting !== null || (e.target as Element | null)?.closest?.('[role=dialog], [role=alertdialog]')) return
    const from = e.shiftKey ? current : 0
    // the text being typed is written first: the show has it
    stopEditing()
    setPresenting(from)
  }
  useEffect(() => {
    const el = rootRef.current?.closest('.de-root') ?? rootRef.current
    if (!el) return
    const on = (e: Event) => onF5.current?.(e as KeyboardEvent)
    el.addEventListener('keydown', on, true)
    return () => el.removeEventListener('keydown', on, true)
  }, [rootRef])

  const onKeyDown = (e: React.KeyboardEvent) => {
    // already handled by the text editor (e.g. Esc that just left text editing)
    if (editor.active || e.defaultPrevented) return
    if (onShapeKey(e)) return
    // the platform's command key and the letter it is pressed with, on any layout
    const command = cmd(e)
    const k = keyOf(e)
    if (command && k === 's') {
      e.preventDefault()
      void viewer.save()
      return
    }
    if (viewer.editable && command && (k === 'z' || k === 'y')) {
      e.preventDefault()
      void undoShapes(k === 'y' || e.shiftKey)
      return
    }
    if (viewer.editable && newSlideKey(e)) {
      e.preventDefault()
      slideCmd('add')
      return
    }
    if (e.key === 'PageDown' || e.key === 'ArrowRight' || (e.key === ' ' && !e.shiftKey)) go(current + 1)
    else if (e.key === 'PageUp' || e.key === 'ArrowLeft') go(current - 1)
    else if (e.key === 'Home') go(0)
    else if (e.key === 'End') go(meta.count - 1)
    else return
    e.preventDefault()
  }

  const selOverlay = (i: number) => {
    const box = drag && drag.slide === i && drag.moved ? drag.cur : selected ? boxOf(modelOf(i), selected.top) : undefined
    if (!box || !selected) return undefined
    return (
      <Selection
        box={box}
        scale={scale}
        onHandle={(mode, e) => {
          const b = boxOf(modelOf(i), selected.top)
          if (b) setDrag({ slide: i, top: selected.top, mode, sx: e.clientX, sy: e.clientY, box: b, cur: b, moved: false, px: e.clientX, py: e.clientY })
        }}
      />
    )
  }

  const slots = []
  for (let i = first; i <= last; i++) {
    slots.push(
      <div key={`${slidesVer}:${i}`} data-drop={viewer.editable || undefined} className={viewer.editable ? 'de-slide-frame de-slide-editable' : 'de-slide-frame'} style={{ top: PAD + i * pitch, left }} data-slide={i + 1}
        onMouseDown={(e) => onSlideMouseDown(i, e)}
        onClick={(e) => followLink(i, e)}
        onMouseOver={(e) => nameLink(i, e)}
        onContextMenu={(e) => {
          if (!viewer.editable) return
          const t = e.target as HTMLElement
          if (editor.active && textRoot.current?.contains(t)) return
          e.preventDefault()
          activateSlide(i)
          const topEl = t.closest('[data-top]') as HTMLElement | null
          if (topEl) {
            const sel = { slide: i, top: Number(topEl.dataset.top) }
            selRef.current = sel
            setSelected(sel)
            setCtxMenu({ x: e.clientX, y: e.clientY, items: shapeMenu() })
          } else {
            const r = e.currentTarget.getBoundingClientRect()
            setCtxMenu({ x: e.clientX, y: e.clientY, items: slideMenu(i, { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale }) })
          }
        }}
      >
        {(pins.get(meta.slides[i]?.path ?? '') ?? []).map((p) => (
          <button
            key={p.id}
            type="button"
            className={'de-cm-pin' + (cmState.active === p.id ? ' on' : '')}
            style={{ left: p.x * scale, top: p.y * scale }}
            title={str.edit.comment}
            aria-label={str.edit.showComment}
            data-thread={p.id}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation()
              cm?.select(p.id, false)
            }}
          >
            {p.who}
          </button>
        ))}
        <SlideSlot
          client={client}
          index={i}
          meta={meta}
          scale={scale}
          live
          editing={editor.slide === i ? editing : undefined}
          overlay={viewer.editable && selected?.slide === i ? selOverlay(i) : undefined}
        />
      </div>,
    )
  }
  const thumbs = []
  if (showThumbs) {
    for (let i = tFirst; i <= tLast; i++) {
      thumbs.push(
        <div
          key={`${slidesVer}:${i}`}
          className="de-thumb"
          style={{ top: 10 + i * tPitch }}
          aria-current={i === current}
          onClick={() => {
            go(i)
            // the slides take the keyboard: the arrow keys, Delete and the viewer's shortcuts work on from here
            scrollRef.current?.focus({ preventScroll: true })
          }}
          onContextMenu={(e) => {
            if (!viewer.editable) return
            e.preventDefault()
            go(i)
            setCtxMenu({ x: e.clientX, y: e.clientY, items: slideMenu(i) })
          }}
        >
          <span className="de-thumb-n">{meta.firstNumber + i}</span>
          <PeersAt client={client} prop="slide" part={meta.slides[i]?.path} />
          <SlideSlot client={client} index={i} meta={meta} scale={tScale} live />
        </div>,
      )
    }
  }

  return (
    <div ref={rootRef} style={{ display: 'flex', flex: 1, minWidth: 0 }}>
      {showThumbs && (
        <div ref={thumbRef} className="de-thumbs">
          <div style={{ height: 20 + meta.count * tPitch, position: 'relative' }}>{thumbs}</div>
        </div>
      )}
      <div style={{ position: 'relative', flex: 1, minWidth: 0, display: 'flex' }}>
        <div
          ref={scrollRef}
          className="de-scroll"
          tabIndex={0}
          onKeyDown={onKeyDown}
          // (the box being edited has put its own on the clipboard already)
          onCopy={(e) => !e.defaultPrevented && copyText(e.currentTarget, e.clipboardData) && e.preventDefault()}
          style={{ outline: 'none' }}
          onMouseDown={(e) => e.target === e.currentTarget && stopEditing()}
        >
          <div ref={slidesRef} style={{ position: 'relative', height: totalH, width: totalW }} onMouseDown={(e) => e.target === e.currentTarget && stopEditing()}>
            {slots}
          </div>
        </div>
        {!headless && <ZoomControl zoom={zoom} effective={scale} onChange={setZoom} />}
        {!viewer.editable && !headless && (
          <button type="button" className="de-mode de-present-btn" title={str.pptx.presentTitle} onClick={() => setPresenting(current)}>
            <Icon name="present" size={14} />
            {str.pptx.present}
          </button>
        )}
        <Status text={str.pptx.status(meta.firstNumber + current, meta.firstNumber + meta.count - 1, str.locale)} onStatus={onStatus} />
        {viewer.editable && (
          <PptxToolbar
            editor={editor}
            shape={
              selected && !editor.active
                ? (() => {
                    const { fill, line, turn, texts } = can(selected)
                    const first = modelOf(selected.slide)?.els.find((e) => e.t === 'shape' && e.sid === texts[0])
                    return { canFill: fill, canLine: line, canText: texts.length > 0, anchor: first?.t === 'shape' ? first.text?.anchor : undefined, canTurn: turn }
                  })()
                : null
            }
            textAnchor={editor.body?.anchor}
            canUndo={hist.undo > 0}
            canRedo={hist.redo > 0}
            onUndo={(redo) => void undoShapes(redo)}
            onInsert={(k) => void insert(k)}
            onFill={(color) => selected && void runShapes(selected.slide, [{ op: 'fill', top: selected.top, color }])}
            onLine={(p) => selected && void runShapes(selected.slide, [{ op: 'line', top: selected.top, ...p }])}
            onArrange={shapeCmd.arrange}
            onRotate={shapeCmd.rotate}
            onAlign={shapeCmd.align}
            onAnchor={shapeCmd.anchor}
            onDuplicate={shapeCmd.duplicate}
            onDelete={shapeCmd.remove}
            onBackground={(color) => void runShapes(current, [{ op: 'bg', color }])}
            onSlide={(k) => slideCmd(k)}
            onPresent={(fromStart) => setPresenting(fromStart ? 0 : current)}
          />
        )}
        {viewer.editable && ctxMenu && <ContextMenu x={ctxMenu.x} y={ctxMenu.y} items={ctxMenu.items} onClose={() => setCtxMenu(null)} />}
        {toast && <Toast text={toast} onDone={() => setToast(null)} />}
        {presenting !== null && <Presenter client={client} meta={meta} start={presenting} onClose={endShow} />}
      </div>
    </div>
  )
}
