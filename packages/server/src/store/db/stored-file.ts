import { mkdir, opendir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { dirname, join, relative, resolve, sep } from 'node:path'
import { randomUUID } from 'node:crypto'
import type { Bucket } from './bucket.ts'

export interface FileStore {
  readonly put: (organisation: string, name: string, bytes: Uint8Array) => Promise<string>
  readonly putAt: (organisation: string, path: string, bytes: Uint8Array) => Promise<void>
  readonly get: (organisation: string, path: string) => Promise<Uint8Array>
  readonly writtenBefore: (organisation: string, moment: Date) => AsyncIterable<string>
  readonly remove: (organisation: string, path: string) => Promise<void>
  readonly removeAll: (organisation: string) => Promise<void>
}
const part = /^(?!\.{1,2}$)[\w.@|:-]+$/

export function filesOnDisk(root: string): FileStore {
  const within = (organisation: string, path: string): string => {
    const home = resolve(root, organisation),
      at = resolve(root, path)
    if (!part.test(organisation) || !at.startsWith(home + sep))
      throw new Error('This file belongs to another organisation')
    return at
  }
  const putAt = async (organisation: string, path: string, bytes: Uint8Array): Promise<void> => {
    const at = within(organisation, path),
      half = `${at}.part`
    await mkdir(dirname(at), { recursive: true })
    await writeFile(half, bytes, { flush: true })
    await rename(half, at)
  }
  return {
    put: async (organisation, name, bytes) => {
      const path = join(organisation, name, randomUUID())
      await putAt(organisation, path, bytes)
      return path
    },
    putAt,
    get: async (organisation, path) => new Uint8Array(await readFile(within(organisation, path))),
    writtenBefore: async function* (organisation, moment) {
      const home = dirname(within(organisation, join(organisation, 'any')))
      await mkdir(home, { recursive: true })
      for await (const entry of await opendir(home, { recursive: true })) {
        const at = join(entry.parentPath, entry.name)
        if (entry.isFile() && (await stat(at)).mtime < moment) yield relative(resolve(root), at)
      }
    },
    remove: (organisation, path) => rm(within(organisation, path), { force: true }),
    removeAll: (organisation) =>
      rm(dirname(within(organisation, join(organisation, 'any'))), { recursive: true, force: true }),
  }
}

const atOnce = 20
export function filesInBucket(bucket: Bucket): FileStore {
  const home = (organisation: string): string => {
    if (!part.test(organisation)) throw new Error('This file belongs to another organisation')
    return `files/${organisation}/`
  }
  const within = (organisation: string, path: string): string => {
    const at = `files/${path}`
    if (!at.startsWith(home(organisation)) || !path.split('/').every((one) => part.test(one)))
      throw new Error('This file belongs to another organisation')
    return at
  }
  const putAt = (organisation: string, path: string, bytes: Uint8Array): Promise<void> =>
    bucket.write(within(organisation, path), bytes)
  return {
    put: async (organisation, name, bytes) => {
      const path = `${organisation}/${name}/${randomUUID()}`
      await putAt(organisation, path, bytes)
      return path
    },
    putAt,
    get: async (organisation, path) => {
      const bytes = await bucket.read(within(organisation, path))
      if (bytes === undefined) throw new Error(`The bucket ${bucket.name} does not have files/${path}`)
      return bytes
    },
    writtenBefore: async function* (organisation, moment) {
      for await (const { key, at } of bucket.list(home(organisation))) if (at < moment) yield key.slice('files/'.length)
    },
    remove: (organisation, path) => bucket.remove(within(organisation, path)),
    removeAll: async (organisation) => {
      let some: Promise<void>[] = []
      for await (const { key } of bucket.list(home(organisation))) {
        some.push(bucket.remove(key))
        if (some.length < atOnce) continue
        await Promise.all(some)
        some = []
      }
      await Promise.all(some)
    },
  }
}
