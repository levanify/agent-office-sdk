import { mkdir, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { giving, isRefusal } from '@office/core'
import { Effect, Schema, Stream } from 'effect'
import { keyInCode } from '../access/move-code.ts'
import { freshKey, printOf } from '../store/db/fresh.ts'
import {
  beginCopying,
  CannotMove,
  closeForGood,
  keepSecrets,
  openAgain,
  readingOut,
  type MoveTrouble,
  type MovingRow,
  type Source,
} from '../store/db/moving-out.ts'
import { outsideListIn, type OutsidePlace } from '../store/db/outside-list.ts'
import { onDisk, type DiskRefused } from '../store/db/trouble.ts'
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
import { orUndo } from './or-undo.ts'
import { ours } from './ours.ts'
import {
  ArchiveWriter,
  freshLock,
  piecesIn,
  sealedFor,
  withOpen,
  type CannotOpen,
  type Kind,
} from './sealed-archive.ts'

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
type OutTrouble = CannotOpen | MoveTrouble
const partSize = 4 * 1024 * 1024,
  rowsAtOnce = 200,
  charactersAtOnce = 4 * 1024 * 1024
const idsIn = (row: string): readonly string[] => row.match(/a_[0-9A-Za-z]{22}/g) ?? []
const readItems = Schema.decodeUnknownEffect(
  Schema.fromJsonString(
    giving({
      before: Schema.Array(giving({ id: Schema.String })),
      after: Schema.Array(giving({ id: Schema.String })),
    }),
  ),
)
const readId = Schema.decodeUnknownEffect(Schema.fromJsonString(Schema.Struct({ id: Schema.String }))),
  readPaths = Schema.decodeUnknownEffect(Schema.fromJsonString(Paths))
const text = (value: unknown): Uint8Array => Buffer.from(JSON.stringify(value))

const withoutItems = Effect.fn('withoutItems')(function* (row: string, leftOut: ReadonlySet<string>) {
  if (!idsIn(row).some((id) => leftOut.has(id))) return row
  const its = yield* ours(readItems(row)),
    stays = ({ id }: { readonly id: string }): boolean => !leftOut.has(id)
  return JSON.stringify({ ...its, before: its.before.filter(stays), after: its.after.filter(stays) })
})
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
  pack(): Effect.Effect<End, MoveTrouble> {
    return Effect.gen({ self: this }, function* () {
      const { organisation, migrations } = this.#source
      yield* this.#put('begin', 0, text({ organisation, migrations } satisfies Begin))
      for (const table of ['person', ...travels] as const) yield* this.#table(table)
      const end = { rows: Object.fromEntries(this.#rows), files: this.#written.size } satisfies End
      yield* this.#put('end', 0, text(end))
      return end
    })
  }
  #put(kind: Kind, lock: number, bytes: Uint8Array): Effect.Effect<void, DiskRefused> {
    return this.#writer.write({ kind, lock, bytes })
  }
  #belongsTo(table: Travels | 'person', { row, artifact }: MovingRow): Effect.Effect<string | undefined> {
    return artifact === null && table === 'source_file'
      ? Effect.map(ours(readId(row)), ({ id }) => this.#source.onlyFor.get(id))
      : Effect.succeed(artifact ?? undefined)
  }
  #lockFor(row: string, own: string | undefined): number {
    const first = [own, ...idsIn(row)].find((id) => id !== undefined && this.#lockOf.has(id))
    return first === undefined ? 0 : (this.#lockOf.get(first) ?? 0)
  }
  #staysBehind(table: Travels | 'person', { row, artifact }: MovingRow, own: string | undefined): boolean {
    if (artifact === null && table === 'access_change') return idsIn(row).some((id) => this.#leftOut.has(id))
    return own !== undefined && this.#leftOut.has(own)
  }
  #table(table: Travels | 'person'): Effect.Effect<void, MoveTrouble> {
    return Effect.gen({ self: this }, function* () {
      const waiting = new Map<number, { readonly rows: readonly string[]; readonly size: number }>()
      const flush = (lock: number, rows: readonly string[]): Effect.Effect<void, DiskRefused> =>
        Effect.gen({ self: this }, function* () {
          waiting.delete(lock)
          yield* this.#put('rows', lock, text({ table, rows } satisfies Rows))
          this.#rows.set(table, (this.#rows.get(table) ?? 0) + rows.length)
        })
      yield* Stream.runForEach(Stream.flattenIterable(this.#source.rows(table)), (one) =>
        Effect.gen({ self: this }, function* () {
          const own = yield* this.#belongsTo(table, one)
          if (this.#staysBehind(table, one, own)) return
          const lock = this.#lockFor(one.row, own),
            row = table === 'folder_change' ? yield* withoutItems(one.row, this.#leftOut) : one.row,
            before = waiting.get(lock) ?? { rows: [], size: 0 },
            now = { rows: [...before.rows, row], size: before.size + row.length }
          waiting.set(lock, now)
          if (withPaths.has(table)) yield* this.#filesIn(row, lock)
          if (now.rows.length >= rowsAtOnce || now.size >= charactersAtOnce) yield* flush(lock, now.rows)
        }),
      )
      for (const [lock, { rows }] of waiting) yield* flush(lock, rows)
    })
  }
  #filesIn(row: string, lock: number): Effect.Effect<void, DiskRefused> {
    return Effect.gen({ self: this }, function* () {
      const { path, original } = yield* ours(readPaths(row))
      for (const one of [path, original]) {
        if (typeof one !== 'string' || this.#written.has(one)) continue
        const bytes = yield* onDisk(() => readFile(join(this.#files, one))),
          parts = Math.ceil(bytes.length / partSize)
        this.#written.add(one)
        yield* this.#put('file', lock, text({ path: one, parts, size: bytes.length } satisfies StoredFile))
        for (let part = 0; part < parts; part++)
          yield* this.#put('part', lock, bytes.subarray(part * partSize, (part + 1) * partSize))
      }
    })
  }
}
const writtenWhole = <T, E>(
  path: string,
  run: (half: string) => Effect.Effect<T, E>,
): Effect.Effect<T, E | DiskRefused> =>
  onDisk(() => rm(`${path}.part`, { force: true })).pipe(
    Effect.andThen(run(`${path}.part`)),
    Effect.tap(onDisk(() => rename(`${path}.part`, path))),
  )
interface Archive {
  readonly to: string
  readonly files: string
  readonly archive: string
  readonly locks: readonly Buffer[]
}
const writeArchive = ({ to, files, archive, locks }: Archive, source: Source): Effect.Effect<End, OutTrouble> =>
  writtenWhole(join(to, archiveFile), (half) =>
    Effect.gen(function* () {
      const end = yield* withOpen(half, { flags: 'ax', mode: 0o600 }, (file) =>
        new Packing(source, files, new ArchiveWriter(file, archive, locks))
          .pack()
          .pipe(Effect.tap(onDisk(() => file.sync()))),
      )
      const last = yield* withOpen(half, { flags: 'r' }, (again) =>
        Stream.runFold(
          piecesIn(again, archive, locks),
          () => '',
          (before, { kind, bytes }) => (kind === 'end' ? Buffer.from(bytes).toString('utf8') : before),
        ),
      )
      if (last !== JSON.stringify(end))
        return yield* new CannotMove({
          reason: 'damaged',
          message: 'The archive cannot be read back. Look at the disk, then start again',
        })
      return end
    }),
  )
const copied = Effect.fn('copied')(function* (
  { owner, files, organisation, to }: MoveOutOptions,
  code: string,
): Effect.fn.Return<MovedOut, OutTrouble> {
  const key = keyInCode(code),
    archive = freshKey('move'),
    receipt = freshKey('receipt'),
    opening = freshKey('opening')
  if (isRefusal(key)) return yield* new CannotMove({ reason: 'wrong_code', message: key.message })
  yield* onDisk(() => mkdir(to, { recursive: true, mode: 0o700 }))
  for (const old of [keysFile, archiveFile]) yield* onDisk(() => rm(join(to, old), { force: true }))
  const done = yield* readingOut(owner, organisation, (source) =>
    Effect.gen(function* () {
      const locks = [freshLock(), ...source.restricted.map(freshLock)],
        end = yield* writeArchive({ to, files, archive, locks }, source)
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
        onDisk(() => writeFile(half, JSON.stringify(outside), { mode: 0o600, flush: true })),
      )
      return {
        archive,
        name: source.organisation.name,
        rows: Object.values(end.rows).reduce((sum, n) => sum + n, 0),
        files: end.files,
        restricted: source.restricted.length,
        leftOut: source.leftOut.length,
      }
    }),
  )
  yield* keepSecrets(owner, organisation, { archive, opening, receipt })
  return done
})
export const moveOut = Effect.fn('moveOut')(function* (
  options: MoveOutOptions,
): Effect.fn.Return<MovedOut, OutTrouble> {
  const { owner, organisation } = options,
    { code } = yield* beginCopying(owner, organisation)
  return yield* copied(options, code).pipe(orUndo(openAgain(owner, organisation)))
})
export const stayHere = (owner: string, organisation: string): Effect.Effect<void, MoveTrouble> =>
  openAgain(owner, organisation)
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
}): Effect.Effect<string, MoveTrouble> => closeForGood(owner, organisation, receipt, outsideListIn(outside))
