import { mkdir, open, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { giving, isRefusal } from '@office/core'
import { Effect, Schema } from 'effect'
import { keyInCode } from '../access/move-code.ts'
import { freshKey, printOf } from '../store/db/fresh.ts'
import {
  beginCopying,
  CannotMove,
  closeForGood,
  keepSecrets,
  openAgain,
  readingOut,
  type MovingRow,
  type Source,
} from '../store/db/moving-out.ts'
import { outsideListIn, type OutsidePlace } from '../store/db/outside-list.ts'
import { travels, type Travels } from '../store/db/travelling.data.ts'
import {
  archiveFile,
  keysFile,
  Paths,
  withPaths,
  type Begin,
  type End,
  type KeysInside,
  type KeysOutside,
  type Rows,
  type StoredFile,
} from './move-files.ts'
import { ArchiveWriter, freshLock, piecesIn, sealedFor, type Kind } from './sealed-archive.ts'

export interface MoveOutOptions {
  readonly owner: string
  readonly files: string
  readonly organisation: string
  readonly to: string
}
export interface MovedOut {
  readonly archive: string
  readonly name: string
  readonly rows: number
  readonly files: number
  readonly restricted: number
  readonly leftOut: number
}
const partSize = 4 * 1024 * 1024,
  rowsAtOnce = 200,
  charactersAtOnce = 4 * 1024 * 1024
const idsIn = (row: string): readonly string[] => row.match(/a_[0-9A-Za-z]{22}/g) ?? []
const Items = giving({
  before: Schema.Array(giving({ id: Schema.String })),
  after: Schema.Array(giving({ id: Schema.String })),
})
const text = (value: unknown): Uint8Array => Buffer.from(JSON.stringify(value))

function withoutItems(row: string, leftOut: ReadonlySet<string>): string {
  if (!idsIn(row).some((id) => leftOut.has(id))) return row
  const its = Schema.decodeUnknownSync(Items)(JSON.parse(row)),
    stays = ({ id }: { readonly id: string }): boolean => !leftOut.has(id)
  return JSON.stringify({ ...its, before: its.before.filter(stays), after: its.after.filter(stays) })
}
class Packing {
  readonly #source: Source
  readonly #files: string
  readonly #writer: ArchiveWriter
  readonly #lockOf: ReadonlyMap<string, number>
  readonly #leftOut: ReadonlySet<string>
  readonly #written = new Set<string>()
  readonly #rows = new Map<string, number>()
  constructor(source: Source, files: string, writer: ArchiveWriter) {
    this.#source = source
    this.#files = files
    this.#writer = writer
    this.#lockOf = new Map(source.restricted.map((id, i) => [id, i + 1]))
    this.#leftOut = new Set(source.leftOut)
  }
  pack() {
    return Effect.gen({ self: this }, function* () {
      const { organisation, migrations } = this.#source
      yield* this.#put('begin', 0, text({ organisation, migrations } satisfies Begin))
      for (const table of ['person', ...travels] as const) yield* this.#table(table)
      const end = { rows: Object.fromEntries(this.#rows), files: this.#written.size } satisfies End
      yield* this.#put('end', 0, text(end))
      return end
    })
  }
  #put(kind: Kind, lock: number, bytes: Uint8Array): Effect.Effect<void> {
    return this.#writer.write({ kind, lock, bytes })
  }
  #locksOf(table: Travels | 'person', { row, artifact }: MovingRow): number {
    const own =
      artifact ??
      (table === 'source_file'
        ? this.#source.onlyFor.get(Schema.decodeUnknownSync(Schema.Struct({ id: Schema.String }))(JSON.parse(row)).id)
        : undefined)
    const first = [own, ...idsIn(row)].find((id) => id !== undefined && this.#lockOf.has(id))
    return first === undefined ? 0 : (this.#lockOf.get(first) ?? 0)
  }
  #staysBehind(table: Travels | 'person', { row, artifact }: MovingRow): boolean {
    if (artifact !== null) return this.#leftOut.has(artifact)
    if (table === 'access_change') return idsIn(row).some((id) => this.#leftOut.has(id))
    return (
      table === 'source_file' &&
      this.#leftOut.has(
        this.#source.onlyFor.get(Schema.decodeUnknownSync(Schema.Struct({ id: Schema.String }))(JSON.parse(row)).id) ??
          '',
      )
    )
  }
  #table(table: Travels | 'person') {
    return Effect.gen({ self: this }, function* () {
      const waiting = new Map<number, { readonly rows: readonly string[]; readonly size: number }>()
      const flush = (lock: number, rows: readonly string[]) =>
        Effect.gen({ self: this }, function* () {
          waiting.delete(lock)
          yield* this.#put('rows', lock, text({ table, rows } satisfies Rows))
          this.#rows.set(table, (this.#rows.get(table) ?? 0) + rows.length)
        })
      for await (const some of this.#source.rows(table)) {
        for (const one of some) {
          if (this.#staysBehind(table, one)) continue
          const lock = this.#locksOf(table, one),
            row = table === 'folder_change' ? withoutItems(one.row, this.#leftOut) : one.row,
            before = waiting.get(lock) ?? { rows: [], size: 0 },
            now = { rows: [...before.rows, row], size: before.size + row.length }
          waiting.set(lock, now)
          if (withPaths.has(table)) yield* this.#filesIn(row, lock)
          if (now.rows.length >= rowsAtOnce || now.size >= charactersAtOnce) yield* flush(lock, now.rows)
        }
      }
      for (const [lock, { rows }] of waiting) yield* flush(lock, rows)
    })
  }
  #filesIn(row: string, lock: number) {
    return Effect.gen({ self: this }, function* () {
      const { path, original } = Schema.decodeUnknownSync(Paths)(JSON.parse(row))
      for (const one of [path, original]) {
        if (typeof one !== 'string' || this.#written.has(one)) continue
        const bytes = yield* Effect.promise(() => readFile(join(this.#files, one))),
          parts = Math.ceil(bytes.length / partSize)
        this.#written.add(one)
        yield* this.#put('file', lock, text({ path: one, parts, size: bytes.length } satisfies StoredFile))
        for (let part = 0; part < parts; part++)
          yield* this.#put('part', lock, bytes.subarray(part * partSize, (part + 1) * partSize))
      }
    })
  }
}
const writtenWhole = Effect.fn('writtenWhole')(function* (path: string, run: (half: string) => Effect.Effect<void>) {
  yield* Effect.promise(() => rm(`${path}.part`, { force: true }))
  yield* run(`${path}.part`)
  yield* Effect.promise(() => rename(`${path}.part`, path))
})
export const moveOut = Effect.fn('moveOut')(function* ({ owner, files, organisation, to }: MoveOutOptions) {
  const { code } = yield* beginCopying(owner, organisation)
  try {
    const key = keyInCode(code),
      archive = freshKey('move'),
      receipt = freshKey('receipt'),
      opening = freshKey('opening')
    if (isRefusal(key)) return yield* new CannotMove({ reason: 'wrong_code', message: key.message })
    yield* Effect.promise(() => mkdir(to, { recursive: true, mode: 0o700 }))
    for (const old of [keysFile, archiveFile]) yield* Effect.promise(() => rm(join(to, old), { force: true }))
    const done = yield* readingOut(owner, organisation, (source) =>
      Effect.gen(function* () {
        const locks = [freshLock(), ...source.restricted.map(freshLock)],
          ended: End[] = []
        yield* writtenWhole(join(to, archiveFile), (half) =>
          Effect.gen(function* () {
            const file = yield* Effect.promise(() => open(half, 'ax', 0o600))
            try {
              ended.push(yield* new Packing(source, files, new ArchiveWriter(file, archive, locks)).pack())
              yield* Effect.promise(() => file.sync())
            } finally {
              yield* Effect.promise(() => file.close())
            }
            const again = yield* Effect.promise(() => open(half, 'r'))
            try {
              let last = ''
              for await (const { kind, bytes } of piecesIn(again, archive, locks))
                if (kind === 'end') last = Buffer.from(bytes).toString('utf8')
              if (last !== JSON.stringify(ended[0]))
                return yield* new CannotMove({ reason: 'damaged', message: 'The archive cannot be read back. Look at the disk, then start again' }
                )
            } finally {
              yield* Effect.promise(() => again.close())
            }
          }),
        )
        const inside: typeof KeysInside.Type = {
          locks: locks.map((l) => l.toString('base64')),
          receipt,
          openingPrint: printOf(opening),
        }
        const outside: typeof KeysOutside.Type = {
          form: 1,
          archive,
          organisation,
          sealed: sealedFor(key, archive, JSON.stringify(inside)),
        }
        yield* writtenWhole(join(to, keysFile), (half) =>
          writeFile(half, JSON.stringify(outside), { mode: 0o600, flush: true }),
        )
        const { rows = {}, files: many = 0 } = ended[0] ?? {}
        return {
          archive,
          name: source.organisation.name,
          rows: Object.values(rows).reduce((sum, n) => sum + n, 0),
          files: many,
          restricted: source.restricted.length,
          leftOut: source.leftOut.length,
        }
      }),
    )
    yield* keepSecrets(owner, organisation, { archive, opening, receipt })
    return done
  } catch (error) {
    yield* openAgain(owner, organisation)
    throw error
  }
})
export const stayHere = (owner: string, organisation: string): Effect.Effect<void> => openAgain(owner, organisation)
export const finishMove = ({
  owner,
  outside,
  organisation,
  receipt,
}: {
  readonly owner: string
  readonly outside: OutsidePlace
  readonly organisation: string
  readonly receipt: string
}): Effect.Effect<string> => closeForGood(owner, organisation, receipt, outsideListIn(outside))
