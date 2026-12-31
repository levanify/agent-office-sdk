import { createPrivateKey } from 'node:crypto'
import { open, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Effect, Schema, Stream } from 'effect'
import { ownMigrations } from '../store/db/migrate.ts'
import { forgetArrived, isHere, loadRows, openArrived, type Arriving, type Batch } from '../store/db/moving-in.ts'
import { CannotMove, type MoveTrouble } from '../store/db/moving-out.ts'
import { outsideListIn, type OutsidePlace } from '../store/db/outside-list.ts'
import { filesOnDisk, type FileStore } from '../store/db/stored-file.ts'
import { ifThere } from '../store/db/if-there.ts'
import { asItCame, onDisk } from '../store/db/trouble.ts'
import { isFile } from './backup.ts'
import { archiveFile, Begin, End, KeysInside, KeysOutside, keysFile, Rows, StoredFile } from './move-files.ts'
import { orUndo } from './or-undo.ts'
import { ours } from './ours.ts'
import { openedWith, piecesIn, withOpen, type CannotOpen, type Piece } from './sealed-archive.ts'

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
const textOf = (bytes: Uint8Array): string => Buffer.from(bytes).toString('utf8')
const readBegin = Schema.decodeUnknownEffect(Schema.fromJsonString(Begin)),
  readRows = Schema.decodeUnknownEffect(Schema.fromJsonString(Rows)),
  readStored = Schema.decodeUnknownEffect(Schema.fromJsonString(StoredFile)),
  readEnd = Schema.decodeUnknownEffect(Schema.fromJsonString(End)),
  readOutside = Schema.decodeUnknownEffect(Schema.fromJsonString(KeysOutside)),
  readInside = Schema.decodeUnknownEffect(Schema.fromJsonString(KeysInside))

type InTrouble = CannotOpen | MoveTrouble
interface Keys extends Pick<typeof KeysInside.Type, 'receipt' | 'openingPrint'> {
  readonly archive: string
  readonly organisation: string
  readonly locks: readonly Buffer[]
}
const readKeys = Effect.fn('readKeys')(function* (from: string, privateKey: string): Effect.fn.Return<Keys, InTrouble> {
  const text = yield* ifThere(() => readFile(join(from, keysFile), 'utf8'))
  if (text === undefined)
    return yield* new CannotMove({
      reason: 'no_archive',
      message: `There is no ${keysFile} in ${from}. It comes apart from the archive. Put both into one folder`,
    })
  const { archive, organisation, sealed } = yield* ours(readOutside(text)),
    opened = yield* Effect.fromResult(openedWith(createPrivateKey(privateKey), archive, sealed)),
    { locks, receipt, openingPrint } = yield* ours(readInside(opened))
  return { archive, organisation, receipt, openingPrint, locks: locks.map((l) => Buffer.from(l, 'base64')) }
})
const beginOf = Effect.fn('beginOf')(function* (
  from: string,
  { archive, locks, organisation }: Keys,
): Effect.fn.Return<Begin, InTrouble> {
  const path = join(from, archiveFile)
  if (!(yield* isFile(path)))
    return yield* new CannotMove({ reason: 'no_archive', message: `There is no ${archiveFile} in ${from}` })
  const begins = yield* withOpen(path, { flags: 'r' }, (file) =>
      Stream.runCollect(
        piecesIn(file, archive, locks).pipe(
          Stream.filter(({ kind }) => kind === 'begin'),
          Stream.mapEffect(({ bytes }) => ours(readBegin(textOf(bytes)))),
        ),
      ),
    ),
    [begin] = begins
  if (begin?.organisation.id !== organisation)
    return yield* new CannotMove({
      reason: 'damaged',
      message: 'The keys and the archive do not belong together. Nothing was changed',
    })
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
  batches(from: string, { archive, locks }: Keys): Stream.Stream<Batch, InTrouble> {
    return Stream.unwrap(
      Effect.map(
        Effect.acquireRelease(
          onDisk(() => open(join(from, archiveFile), 'r')),
          (file) => asItCame<void, never, never>(onDisk(() => file.close())),
        ),
        (file) =>
          Stream.flattenIterable(Stream.mapEffect(piecesIn(file, archive, locks), (piece) => this.#take(piece))),
      ),
    ).pipe(Stream.concat(Stream.fromEffectDrain(this.#isWhole())))
  }
  #take({ kind, bytes }: Piece): Effect.Effect<readonly Batch[], InTrouble> {
    return Effect.gen({ self: this }, function* () {
      if (kind === 'rows') {
        const { table, rows } = yield* ours(readRows(textOf(bytes)))
        this.#counts.set(table, (this.#counts.get(table) ?? 0) + rows.length)
        return [{ table, rows }]
      }
      if (kind === 'end') this.#end = yield* ours(readEnd(textOf(bytes)))
      if (kind === 'file') this.#file = yield* ours(readStored(textOf(bytes)))
      if (kind === 'part') this.#parts = [...this.#parts, bytes]
      if (kind === 'file' || kind === 'part') yield* this.#keepIfWhole()
      return []
    })
  }
  #isWhole(): Effect.Effect<void, CannotMove> {
    return Effect.suspend(() =>
      this.#end !== undefined &&
      this.#end.files === this.#files &&
      Object.entries(this.#end.rows).every(([table, n]) => this.#counts.get(table) === n)
        ? Effect.void
        : new CannotMove({
            reason: 'damaged',
            message: 'The archive does not hold what it says. Nothing was changed',
          }),
    )
  }
  #keepIfWhole(): Effect.Effect<void, MoveTrouble> {
    return Effect.gen({ self: this }, function* () {
      const its = this.#file
      if (its === undefined || this.#parts.length < its.parts) return
      const bytes = Buffer.concat(this.#parts)
      if (bytes.length !== its.size)
        return yield* new CannotMove({
          reason: 'damaged',
          message: 'A stored file in the archive is not whole. Nothing was changed',
        })
      yield* this.#store.putAt(this.#organisation, its.path, bytes)
      this.#file = undefined
      this.#parts = []
      this.#files++
    })
  }
}
export const moveIn = Effect.fn('moveIn')(function* ({
  owner,
  files,
  from,
  privateKey,
}: MoveInOptions): Effect.fn.Return<MovedIn, InTrouble> {
  const keys = yield* readKeys(from, privateKey),
    begin = yield* beginOf(from, keys),
    ours = yield* ownMigrations(),
    { organisation } = begin
  if (JSON.stringify(begin.migrations) !== JSON.stringify(ours))
    return yield* new CannotMove({
      reason: 'other_version',
      message:
        'The two servers do not have the same version. Bring both up to the same one, then make the archive again',
    })
  const arriving: Arriving = {
      archive: keys.archive,
      organisation,
      openingPrint: keys.openingPrint,
      receipt: keys.receipt,
    },
    store = filesOnDisk(files),
    answer: MovedIn = { organisation: organisation.id, receipt: keys.receipt, restricted: keys.locks.length - 1 }
  if ((yield* isHere(owner, arriving)) !== undefined) return answer
  yield* loadRows(owner, arriving, new Unpacking(store, organisation.id).batches(from, keys)).pipe(
    orUndo(
      Effect.flatMap(isHere(owner, arriving), (its) =>
        its === undefined ? store.removeAll(organisation.id) : Effect.void,
      ),
    ),
  )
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
}): Effect.fn.Return<void, MoveTrouble> {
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
}): Effect.fn.Return<void, MoveTrouble> {
  yield* forgetArrived(owner, organisation)
  yield* filesOnDisk(files).removeAll(organisation)
})
