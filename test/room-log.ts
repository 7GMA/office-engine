// A room's log as an earlier release made it, replayed by a build (`collab-old-logs.test.ts` this one,
// `scripts/room-log.ts` the release that makes the fixtures): the build's modules are loaded from its checkout.
import type { CollabHub } from '../src/collab/hub'
import type { Collab } from '../src/collab'
import type { Batch, Snapshot } from '../src/collab/protocol'
import type { DocumentClient } from '../src/core/worker/client'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import { isNode, local, parseRaw, rootEl, serialize, type RNode } from '../src/core/raw'

export type Format = 'docx' | 'xlsx' | 'pptx'

/** a fixture file, `test/fixtures/rooms/<format>.json` */
export interface RoomFixture {
  /** the version of the release that made it */
  release: string
  format: Format
  /** the file the room was opened from, base64 */
  base: string
  cases: {
    name: string
    log: Batch[]
    /** the release's own snapshot of the whole log, as it is taken before an upgrade; `file`: the file to open for it (not of a docx: its upload) */
    old?: { snapshot: Snapshot; file?: string }
    /** what the release showed after the whole log */
    shown: string[]
  }[]
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

export async function loadBuild(root: string) {
  const m = <T>(p: string) => import(`${root}/src/${p}`) as Promise<T>
  return {
    ...(await m<typeof import('../src/core/worker/client')>('core/worker/client.ts')),
    ...(await m<typeof import('../src/collab')>('collab/index.ts')),
    ...(await m<typeof import('../src/collab/hub')>('collab/hub.ts')),
    ...(await m<typeof import('../src/collab/transport')>('collab/transport.ts')),
    ...(await m<typeof import('../src/collab/hosts')>('collab/hosts.ts')),
    ...(await m<typeof import('../src/react/docx/DocxEditor')>('react/docx/DocxEditor.ts')),
    ...(await m<typeof import('../src/core/zip')>('core/zip.ts')),
    ...(await m<typeof import('../src/core/source')>('core/source.ts')),
  }
}
export type Build = Awaited<ReturnType<typeof loadBuild>>

export interface Copy {
  client: DocumentClient
  collab?: Collab
  editor?: DocxEditor
  st?: { blocks: { t: string; ro?: boolean }[] }
  errors: string[]
}

export async function openCopy(t: Build, format: Format, file: Blob): Promise<Copy> {
  const client = await t.DocumentClient.open(file, { worker: false })
  const c: Copy = { client, errors: [] }
  if (format === 'docx') {
    const st = { blocks: [] as { t: string; ro?: boolean }[], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...(b as typeof st.blocks)))
    const done = new Promise<void>((r) => client.on('docx:done', () => r()))
    void client.call('docx.start')
    await done
    c.st = st
    c.editor = new t.DocxEditor(client, st as never, () => {})
    t.registerHost(client, 'docx', { editor: c.editor, st } as never)
  }
  return c
}

export function join(t: Build, c: Copy, hub: CollabHub, name: string, base?: number) {
  c.collab = t.startCollab(c.client, { transport: new t.MemoryTransport(hub, () => 0), room: 'r', user: { name }, base, digestDelay: 5 })
  c.collab.on('error', (e) => c.errors.push((e as Error).message))
  c.collab.on('diverged', (seq) => c.errors.push(`diverged at ${seq}`))
}

export async function settle(copies: Copy[]) {
  for (let i = 0; i < 600; i++) {
    await sleep(5)
    await Promise.all(copies.map((c) => c.collab!.session.idle()))
    const at = copies.map((c) => c.collab!)
    if (at.some((c) => c.status === 'error')) return
    if (at.every((c) => c.pending === 0 && c.status === 'live') && !copies.some((c) => c.editor?.busy) && new Set(at.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error(`did not settle: ${copies.map((c) => `${c.collab!.status} ${c.collab!.session.error ?? ''}`).join(' | ')}`)
}

export const toBase64 = async (b: Blob) => Buffer.from(await b.arrayBuffer()).toString('base64')
export const fromBase64 = (s: string) => new Blob([Buffer.from(s, 'base64')])

/** what a copy that joins the room of `log` shows, from the start or from a snapshot (`file`: what it opens then) */
export async function replay(t: Build, format: Format, base: Blob, log: Batch[], from?: { snapshot: Snapshot; file?: Blob }) {
  const after = structuredClone(log.filter((b) => !from || b.seq > from.snapshot.seq))
  const hub = new t.CollabHub({ loadLog: () => ({ log: after, snapshot: structuredClone(from?.snapshot) }) })
  const c = await openCopy(t, format, from?.file ?? base)
  try {
    join(t, c, hub, 'joiner', from?.snapshot.seq)
    await settle([c])
    return { shown: await shown(t, c.client), errors: c.errors }
  } finally {
    c.collab?.close()
    c.client.destroy()
  }
}

/** the build's own snapshot of the room at `seq` */
export async function snapshotAt(t: Build, format: Format, base: Blob, log: Batch[], seq: number) {
  const client = await t.DocumentClient.open(base, { worker: false })
  const snapshot = await t.compact(client, { batches: structuredClone(log.filter((b) => b.seq <= seq)) })
  const file = format === 'docx' ? undefined : await client.call('save')
  client.destroy()
  return { snapshot, file }
}

// ---------------------------------------------------------------- what a saved file shows

const kids = (n: RNode | undefined, name?: string) => (n?.c ?? []).filter((c): c is RNode => isNode(c) && (!name || local(c.q) === name))
const kid = (n: RNode | undefined, name: string) => kids(n, name)[0]
const attrs = (n: RNode): Record<string, string> => Object.fromEntries([...n.a.matchAll(/([\w:.-]+)="([^"]*)"/g)].map((m) => [m[1], m[2]]))
const textOf = (n: RNode): string => (n.c ?? []).map((c) => (isNode(c) ? textOf(c) : typeof c === 'string' ? c : '')).join('')
const lines = (s: string) => s.replace(/<\?xml[^>]*>\s*/, '').replace(/></g, '>\n<').split('\n')

/**
 * The content of the file the client saves, a line per thing shown: a sheet's cells with their formats written out (a
 * format's index says nothing: each release adds its own to the table), slides element by element, the paragraphs of a
 * document with their runs cut apart alike.
 */
export async function shown(t: Build, client: DocumentClient): Promise<string[]> {
  const zip = await t.ZipArchive.open(await t.openSource(await client.call('save')))
  const names = zip.list().map((e) => e.name)
  const text = async (name: string) => new TextDecoder().decode(await zip.bytes(name))
  const root = async (name: string) => rootEl(parseRaw(await text(name)))!
  const parts = (re: RegExp) => names.filter((n) => re.test(n)).sort()
  const out: string[] = []
  for (const name of parts(/^ppt\/slides\/[^/]+\.xml$/)) out.push(name, ...lines(await text(name)))
  if (names.includes('word/document.xml')) {
    for (const p of lines(serialize((await root('word/document.xml'))))) out.push(p.replace(/ w(14)?:(id|date|rsid\w*|paraId|textId)="[^"]*"/g, ''))
  }
  if (!names.includes('xl/workbook.xml')) return out
  const shared = names.includes('xl/sharedStrings.xml') ? kids(await root('xl/sharedStrings.xml'), 'si').map(textOf) : []
  const styles = names.includes('xl/styles.xml') ? await root('xl/styles.xml') : undefined
  const list = (name: string) => kids(kid(styles, name))
  const numFmts = new Map(list('numFmts').map((n) => [attrs(n).numFmtId, attrs(n).formatCode]))
  const [fonts, fills, borders] = ['fonts', 'fills', 'borders'].map((x) => list(x).map((n) => serialize(n)))
  const formats = list('cellXfs').map((n) => {
    const a = attrs(n)
    return `${numFmts.get(a.numFmtId) ?? a.numFmtId} ${fonts[+a.fontId]} ${fills[+a.fillId]} ${borders[+a.borderId]} ${kids(n).map((c) => serialize(c)).join('')}`
  })
  const format = (s: string | undefined) => (s === undefined || s === '0' ? '' : formats[+s])
  for (const name of parts(/^xl\/(tables|comments)[^/]*(\/[^/]+)?\.xml$/)) out.push(name, ...lines(await text(name)))
  out.push(...kids(kid(await root('xl/workbook.xml'), 'definedNames')).map((n) => serialize(n)))
  for (const name of parts(/^xl\/worksheets\/[^/]+\.xml$/)) {
    out.push(name)
    for (const el of kids(await root(name))) {
      const tag = local(el.q)
      if (tag === 'dimension') continue
      if (tag !== 'sheetData') {
        out.push(serialize(el).replace(/ dxfId="\d+"/g, ''))
        continue
      }
      for (const row of kids(el, 'row')) {
        const { r, spans: _, s, ...rest } = attrs(row)
        if (s !== undefined || Object.keys(rest).length) out.push(`row ${r} ${format(s)} ${JSON.stringify(Object.entries(rest).sort())}`)
        for (const c of kids(row, 'c')) {
          const a = attrs(c)
          const f = kid(c, 'f')
          const v = kid(c, 'v')
          const is = kid(c, 'is')
          const value = is ? textOf(is) : v ? (a.t === 's' ? shared[+textOf(v)] : textOf(v)) : ''
          const what = f ? `=${textOf(f)} ${JSON.stringify(attrs(f))}` : value === '' ? '' : `${a.t === 's' || a.t === 'inlineStr' ? 'str' : (a.t ?? 'n')}:${value}`
          if (what || format(a.s)) out.push(`${a.r} ${what} ${format(a.s)}`)
        }
      }
    }
  }
  return out
}
