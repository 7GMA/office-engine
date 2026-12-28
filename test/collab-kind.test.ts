// A room whose history was made with its file opened as another kind of document is not joined: it would show without
// those changes, and say nothing. One stray operation among a room's own locks nobody out.
import { describe, expect, test } from 'bun:test'
import { compact } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { OPS_REV, type Batch } from '../src/collab/protocol'
import { fromBase64, join, loadBuild, openCopy, settle, type Format, type RoomFixture } from './room-log'
import docx from './fixtures/rooms/docx.json'
import pptx from './fixtures/rooms/pptx.json'
import xlsx from './fixtures/rooms/xlsx.json'

const build = await loadBuild(`${import.meta.dir}/..`)
const rooms = Object.fromEntries(([docx, pptx, xlsx] as unknown as RoomFixture[]).map((f) => [f.format, f])) as Record<Format, RoomFixture>
const FORMATS = ['docx', 'pptx', 'xlsx'] as const

/** the operations of the first edit of a format's room */
const own = (f: Format) => rooms[f].cases[0].log[0].ops
const stray = [{ t: 'del', pid: 2 }]
const batches = (...list: [ops: unknown[], rev: number][]): Batch[] => list.map(([ops, rev], i) => ({ seq: i + 1, site: 1, base: i, id: `1.${i + 1}.a`, rev, ops }))

async function enter(format: Format, log: Batch[]) {
  const hub = new CollabHub({ loadLog: () => ({ log: structuredClone(log) }) })
  const c = await openCopy(build, format, fromBase64(rooms[format].base))
  join(build, c, hub, 'joiner')
  await settle([c])
  const { status } = c.collab!
  const { error } = c.collab!.session
  const kept = hub.rooms.get('r')!.log
  c.collab!.close()
  c.client.destroy()
  return { status, error, kept }
}

async function refused(format: Format, log: Batch[]) {
  const got = await enter(format, log)
  expect(got.status).toBe('error')
  expect(got.error).toContain('another kind of document')
  // the history is as it was
  expect(got.kept).toEqual(log)
  const server = await build.DocumentClient.open(fromBase64(rooms[format].base), { worker: false })
  await expect(compact(server, { batches: log })).rejects.toThrow('another kind of document')
  server.destroy()
}

describe('a history of another kind of document', () => {
  for (const format of FORMATS) {
    test(`a ${format} joins from a snapshot with only an operation it does not know after it`, async () => {
      const server = await build.DocumentClient.open(fromBase64(rooms[format].base), { worker: false })
      const from = { seq: 1, ctx: [{ seq: 1, site: 1, ops: own(format) }], ...(format === 'docx' ? { init: [] } : {}) }
      const log = [{ seq: 2, site: 1, base: 1, id: '1.2.a', rev: OPS_REV, ops: stray }]
      expect((await compact(server, { from, batches: log })).seq).toBe(2)
      server.destroy()
    })
  }
  for (const format of FORMATS) {
    for (const from of FORMATS) {
      if (from === format) continue
      test(`a ${format} does not join a ${from} history`, () => refused(format, batches([own(from), 1])))
    }
    test(`a ${format}: earlier revisions made another kind's, edits of its own came after`, () => refused(format, batches([own(format === 'docx' ? 'xlsx' : 'docx'), 1], [own(format), OPS_REV])))
    test(`a ${format}: nothing in the history is known`, () => refused(format, batches([stray, OPS_REV])))
    for (const rev of [1, OPS_REV]) {
      test(`a ${format} joins its own history with one stray operation of revision ${rev}`, async () => {
        const got = await enter(format, batches([own(format), rev], [stray, rev]))
        expect([got.status, got.error]).toEqual(['live', undefined])
      })
    }
  }
})
