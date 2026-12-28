/** Where the reference server keeps its rooms: a directory or an S3 bucket (also read by `snapshot-rooms.ts`). */
import { closeSync, existsSync, fsyncSync, mkdirSync, openSync, readdirSync, renameSync, rmSync, writeSync } from 'node:fs'
import { dirname, join, relative } from 'node:path'
import { S3Client } from 'bun'
import type { BlobStore } from '../src/collab/store'

export function dirStore(dir: string): BlobStore {
  return {
    async get(key) {
      const f = Bun.file(join(dir, key))
      return (await f.exists()) ? new Uint8Array(await f.arrayBuffer()) : null
    },
    async put(key, data) {
      // stored means on the disk: the bytes, then the name (a power cut after a rename the disk had not written left
      // an empty head.json, and a room that no longer loads)
      const path = join(dir, key)
      mkdirSync(dirname(path), { recursive: true })
      const fd = openSync(path + '.tmp', 'w')
      try {
        for (let at = 0; at < data.length; ) at += writeSync(fd, data, at)
        fsyncSync(fd)
      } finally {
        closeSync(fd)
      }
      renameSync(path + '.tmp', path)
      try {
        const dfd = openSync(dirname(path), 'r')
        try {
          fsyncSync(dfd)
        } finally {
          closeSync(dfd)
        }
      } catch {
        // (a directory cannot be opened to be synced everywhere: Windows)
      }
    },
    async list(prefix) {
      const base = prefix.slice(0, prefix.lastIndexOf('/') + 1)
      if (!existsSync(join(dir, base))) return []
      // (all there is but a file still being written: a list of the endings that count left one out, and a pruned room
      // lost the upload its snapshot opens)
      return readdirSync(join(dir, base), { recursive: true, withFileTypes: true })
        // (a link is listed as what it stands for is read: see `get`)
        .filter((e) => !e.isDirectory())
        .map((e) => base + relative(join(dir, base), join(e.parentPath, e.name)).replaceAll('\\', '/'))
        .filter((k) => k.startsWith(prefix) && !k.endsWith('.tmp'))
    },
    async delete(key) {
      rmSync(join(dir, key), { force: true })
    },
  }
}

export function s3Store(bucket: string): BlobStore {
  const s3 = new S3Client({ bucket })
  return {
    async get(key) {
      try {
        return new Uint8Array(await s3.file(key).arrayBuffer())
      } catch (e) {
        const err = e as { code?: string; message?: string }
        if (err.code === 'NoSuchKey' || /NoSuchKey|not found/i.test(err.message ?? '')) return null
        throw e
      }
    },
    async put(key, data) {
      await s3.write(key, data)
    },
    async list(prefix) {
      const keys: string[] = []
      let token: string | undefined
      do {
        const r = await s3.list({ prefix, continuationToken: token })
        for (const c of r.contents ?? []) keys.push(c.key)
        token = r.isTruncated ? r.nextContinuationToken : undefined
      } while (token)
      return keys
    },
    async delete(key) {
      await s3.delete(key)
    },
  }
}
