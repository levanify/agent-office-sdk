import { Effect, Stream } from 'effect'
import type { DatabaseTrouble } from './trouble.ts'
import { mkdir, opendir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { dirname, join, relative, resolve, sep } from 'node:path'
import { randomUUID } from 'node:crypto'
import type { Bucket } from './bucket.ts'

export interface FileStore {
  readonly put: (organisation: string, name: string, bytes: Uint8Array) => Effect.Effect<string, DatabaseTrouble>
  readonly putAt: (organisation: string, path: string, bytes: Uint8Array) => Effect.Effect<void, DatabaseTrouble>
  readonly get: (organisation: string, path: string) => Effect.Effect<Uint8Array, DatabaseTrouble>
  readonly writtenBefore: (organisation: string, moment: Date) => Stream.Stream<string, DatabaseTrouble>
  readonly remove: (organisation: string, path: string) => Effect.Effect<void, DatabaseTrouble>
  readonly removeAll: (organisation: string) => Effect.Effect<void, DatabaseTrouble>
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
  const putAt = (organisation: string, path: string, bytes: Uint8Array): Effect.Effect<void, DatabaseTrouble> =>
    Effect.gen(function* () {
      const at = within(organisation, path),
        half = `${at}.part`
      yield* Effect.promise(() => mkdir(dirname(at), { recursive: true }))
      yield* Effect.promise(() => writeFile(half, bytes, { flush: true }))
      yield* Effect.promise(() => rename(half, at))
    })
  return {
    put: (organisation, name, bytes) =>
      Effect.gen(function* () {
        const path = join(organisation, name, randomUUID())
        yield* putAt(organisation, path, bytes)
        return path
      }),
    putAt,
    get: (organisation, path) =>
      Effect.gen(function* () {
        return new Uint8Array(yield* Effect.promise(() => readFile(within(organisation, path))))
      }),
    writtenBefore: (organisation, moment) =>
      Stream.unwrap(
        Effect.promise(async () => {
          const home = dirname(within(organisation, join(organisation, 'any')))
          await mkdir(home, { recursive: true })
          return Stream.fromAsyncIterable(await opendir(home, { recursive: true }), (error) => error)
        }),
      ).pipe(
        Stream.orDie,
        Stream.filter((entry) => entry.isFile()),
        Stream.map((entry) => join(entry.parentPath, entry.name)),
        Stream.filterEffect((at) =>
          Effect.map(
            Effect.promise(() => stat(at)),
            ({ mtime }) => mtime < moment,
          ),
        ),
        Stream.map((at) => relative(resolve(root), at)),
      ),
    remove: (organisation, path) => Effect.promise(() => rm(within(organisation, path), { force: true })),
    removeAll: (organisation) =>
      Effect.promise(() =>
        rm(dirname(within(organisation, join(organisation, 'any'))), { recursive: true, force: true }),
      ),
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
  const putAt = (organisation: string, path: string, bytes: Uint8Array): Effect.Effect<void, DatabaseTrouble> =>
    bucket.write(within(organisation, path), bytes)
  return {
    put: (organisation, name, bytes) =>
      Effect.gen(function* () {
        const path = `${organisation}/${name}/${randomUUID()}`
        yield* putAt(organisation, path, bytes)
        return path
      }),
    putAt,
    get: (organisation, path) =>
      Effect.gen(function* () {
        const bytes = yield* bucket.read(within(organisation, path))
        if (bytes === undefined) throw new Error(`The bucket ${bucket.name} does not have files/${path}`)
        return bytes
      }),
    writtenBefore: (organisation, moment) =>
      bucket.list(home(organisation)).pipe(
        Stream.filter(({ at }) => at < moment),
        Stream.map(({ key }) => key.slice('files/'.length)),
      ),
    remove: (organisation, path) => bucket.remove(within(organisation, path)),
    removeAll: (organisation) =>
      Stream.runForEachArray(Stream.rechunk(bucket.list(home(organisation)), atOnce), (some) =>
        Effect.forEach(some, ({ key }) => bucket.remove(key), { concurrency: 'unbounded', discard: true }),
      ),
  }
}
