import { createPrivateKey } from 'node:crypto'
import { open, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Effect, Schema } from 'effect'
import { ownMigrations } from '../store/db/migrate.ts'
import { forgetArrived, isHere, loadRows, openArrived, type Arriving, type Batch } from '../store/db/moving-in.ts'
import { CannotMove } from '../store/db/moving-out.ts'
import { outsideListIn, type OutsidePlace } from '../store/db/outside-list.ts'
import { filesOnDisk, type FileStore } from '../store/db/stored-file.ts'
import { ifThere } from './backup.ts'
import { archiveFile, Begin, End, KeysInside, KeysOutside, keysFile, Rows, StoredFile } from './move-files.ts'
import { openedWith, piecesIn } from './sealed-archive.ts'

export interface MoveInOptions {
  readonly owner: string
  readonly files: string
  readonly from: string
  readonly privateKey: string
}
export interface MovedIn {
  readonly organisation: string
  readonly receipt: string
  readonly restricted: number
}
const json = <T>(schema: Schema.Codec<T, unknown>, bytes: Uint8Array): T =>
  Schema.decodeUnknownSync(schema)(JSON.parse(Buffer.from(bytes).toString('utf8')))

const readKeys = Effect.fn('readKeys')(function* (from: string, privateKey: string) {
  const text = yield* ifThere(readFile(join(from, keysFile), 'utf8'))
  if (text === undefined)
    return yield* new CannotMove({ reason: 'no_archive', message: `There is no ${keysFile} in ${from}. It comes apart from the archive. Put both into one folder` }
    )
  const { archive, organisation, sealed } = Schema.decodeUnknownSync(KeysOutside)(JSON.parse(text)),
    inside = Schema.decodeUnknownSync(KeysInside)(JSON.parse(openedWith(createPrivateKey(privateKey), archive, sealed)))
  return { archive, organisation, ...inside, locks: inside.locks.map((l) => Buffer.from(l, 'base64')) }
})
type Keys = Awaited<ReturnType<typeof readKeys>>
const beginOf = Effect.fn('beginOf')(function* (from: string, { archive, locks, organisation }: Keys) {
  const file = yield* ifThere(open(join(from, archiveFile), 'r')),
    begins: Begin[] = []
  if (file === undefined) return yield* new CannotMove({ reason: 'no_archive', message: `There is no ${archiveFile} in ${from}` })
  try {
    for await (const { kind, bytes } of piecesIn(file, archive, locks))
      if (kind === 'begin') begins.push(json(Begin, bytes))
  } finally {
    yield* Effect.promise(() => file.close())
  }
  const [begin] = begins
  if (begin?.organisation.id !== organisation)
    return yield* new CannotMove({ reason: 'damaged', message: 'The keys and the archive do not belong together. Nothing was changed' })
  return begin
})
class Unpacking {
  readonly #store: FileStore
  readonly #organisation: string
  readonly #counts = new Map<string, number>()
  #files = 0
  #file: StoredFile | undefined
  #parts: readonly Uint8Array[] = []
  #end: End | undefined
  constructor(store: FileStore, organisation: string) {
    this.#store = store
    this.#organisation = organisation
  }
  async *batches(from: string, { archive, locks }: Keys): AsyncIterable<Batch> {
    const file = yield* Effect.promise(() => open(join(from, archiveFile), 'r'))
    try {
      for await (const { kind, bytes } of piecesIn(file, archive, locks)) {
        if (kind === 'rows') {
          const { table, rows } = json(Rows, bytes)
          this.#counts.set(table, (this.#counts.get(table) ?? 0) + rows.length)
          yield { table, rows }
        }
        if (kind === 'file') {
          this.#file = json(StoredFile, bytes)
          yield* this.#keepIfWhole()
        }
        if (kind === 'part') {
          this.#parts = [...this.#parts, bytes]
          yield* this.#keepIfWhole()
        }
        if (kind === 'end') this.#end = json(End, bytes)
      }
    } finally {
      yield* Effect.promise(() => file.close())
    }
    if (
      this.#end === undefined ||
      this.#end.files !== this.#files ||
      Object.entries(this.#end.rows).some(([table, n]) => this.#counts.get(table) !== n)
    )
      return yield* new CannotMove({ reason: 'damaged', message: 'The archive does not hold what it says. Nothing was changed' })
  }
  #keepIfWhole() {
    return Effect.gen({ self: this }, function* () {
      const its = this.#file
      if (its === undefined || this.#parts.length < its.parts) return
      const bytes = Buffer.concat(this.#parts)
      if (bytes.length !== its.size)
        return yield* new CannotMove({ reason: 'damaged', message: 'A stored file in the archive is not whole. Nothing was changed' })
      yield* this.#store.putAt(this.#organisation, its.path, bytes)
      this.#file = undefined
      this.#parts = []
      this.#files++
    })
  }
}
export const moveIn = Effect.fn('moveIn')(function* ({ owner, files, from, privateKey }: MoveInOptions) {
  const keys = yield* readKeys(from, privateKey),
    begin = yield* beginOf(from, keys),
    ours = yield* ownMigrations(),
    { organisation } = begin
  if (JSON.stringify(begin.migrations) !== JSON.stringify(ours))
    return yield* new CannotMove({ reason: 'other_version', message: 'The two servers do not have the same version. Bring both up to the same one, then make the archive again' }
    )
  const arriving: Arriving = {
      archive: keys.archive,
      organisation,
      openingPrint: keys.openingPrint,
      receipt: keys.receipt,
    },
    before = yield* isHere(owner, arriving)
  const answer: MovedIn = { organisation: organisation.id, receipt: keys.receipt, restricted: keys.locks.length - 1 }
  if (before !== undefined) return answer
  const unpacking = new Unpacking(filesOnDisk(files), organisation.id)
  try {
    yield* loadRows(owner, arriving, unpacking.batches(from, keys))
  } catch (error) {
    if ((yield* isHere(owner, arriving)) === undefined) yield* filesOnDisk(files).removeAll(organisation.id)
    throw error
  }
  return answer
})
export const openMovedIn = Effect.fn('openMovedIn')(function* ({
  owner,
  organisation,
  opening,
  outside,
}: {
  readonly owner: string
  readonly organisation: string
  readonly opening: string
  readonly outside: OutsidePlace
}) {
  yield* openArrived(owner, organisation, opening, outsideListIn(outside))
})
export const forgetMovedIn = Effect.fn('forgetMovedIn')(function* ({
  owner,
  files,
  organisation,
}: {
  readonly owner: string
  readonly files: string
  readonly organisation: string
}) {
  yield* forgetArrived(owner, organisation)
  yield* filesOnDisk(files).removeAll(organisation)
})
