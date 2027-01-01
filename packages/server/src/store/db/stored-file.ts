import { toTheEnd } from './to-the-end.ts'
import { Effect, Stream } from 'effect'
import { diskRefused, onDisk, type DatabaseTrouble } from './trouble.ts'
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
const notOurs = (): Effect.Effect<never> => Effect.die(new Error('This file belongs to another organisation'))

export function filesOnDisk(root: string): FileStore {
  const within = (organisation: string, path: string): Effect.Effect<string> => {
    const home = resolve(root, organisation),
      at = resolve(root, path)
    return part.test(organisation) && at.startsWith(home + sep) ? Effect.succeed(at) : notOurs()
  }
  const homeOf = (organisation: string): Effect.Effect<string> =>
    Effect.map(within(organisation, join(organisation, 'any')), dirname)
  const putAt = (organisation: string, path: string, bytes: Uint8Array): Effect.Effect<void, DatabaseTrouble> =>
    Effect.gen(function* () {
      const at = yield* within(organisation, path),
        half = `${at}.part`
      yield* onDisk(() => mkdir(dirname(at), { recursive: true }))
      yield* onDisk(() => writeFile(half, bytes, { flush: true }))
      yield* onDisk(() => rename(half, at))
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
        const at = yield* within(organisation, path)
        return new Uint8Array(yield* onDisk(() => readFile(at)))
      }),
    writtenBefore: (organisation, moment) =>
      Stream.unwrap(
        Effect.gen(function* () {
          const home = yield* homeOf(organisation)
          yield* onDisk(() => mkdir(home, { recursive: true }))
          return Stream.fromAsyncIterable(yield* onDisk(() => opendir(home, { recursive: true })), diskRefused)
        }),
      ).pipe(
        Stream.filter((entry) => entry.isFile()),
        Stream.map((entry) => join(entry.parentPath, entry.name)),
        Stream.filterEffect((at) =>
          Effect.map(
            onDisk(() => stat(at)),
            ({ mtime }) => mtime < moment,
          ),
        ),
        Stream.map((at) => relative(resolve(root), at)),
      ),
    remove: (organisation, path) =>
      Effect.flatMap(within(organisation, path), (at) => onDisk(() => rm(at, { force: true }))),
    removeAll: (organisation) =>
      Effect.flatMap(homeOf(organisation), (home) => onDisk(() => rm(home, { recursive: true, force: true }))),
  }
}

const atOnce = 20
export function filesInBucket(bucket: Bucket): FileStore {
  const homeOf = (organisation: string): Effect.Effect<string> =>
    part.test(organisation) ? Effect.succeed(`files/${organisation}/`) : notOurs()
  const within = (organisation: string, path: string): Effect.Effect<string> =>
    Effect.flatMap(homeOf(organisation), (home) => {
      const at = `files/${path}`
      return at.startsWith(home) && path.split('/').every((one) => part.test(one)) ? Effect.succeed(at) : notOurs()
    })
  const putAt = (organisation: string, path: string, bytes: Uint8Array): Effect.Effect<void, DatabaseTrouble> =>
    Effect.flatMap(within(organisation, path), (at) => bucket.write(at, bytes))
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
        const bytes = yield* bucket.read(yield* within(organisation, path))
        if (bytes === undefined)
          return yield* Effect.die(new Error(`The bucket ${bucket.name} does not have files/${path}`))
        return bytes
      }),
    writtenBefore: (organisation, moment) =>
      Stream.unwrap(Effect.map(homeOf(organisation), (home) => bucket.list(home))).pipe(
        Stream.filter(({ at }) => at < moment),
        Stream.map(({ key }) => key.slice('files/'.length)),
      ),
    remove: (organisation, path) => Effect.flatMap(within(organisation, path), bucket.remove),
    removeAll: (organisation) =>
      Effect.flatMap(homeOf(organisation), (home) =>
        Stream.runForEachArray(Stream.rechunk(bucket.list(home), atOnce), (some) =>
          toTheEnd(some.map(({ key }) => bucket.remove(key))),
        ),
      ),
  }
}
