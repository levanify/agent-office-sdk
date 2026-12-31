import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { copyFile, mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { ownData } from '@office/core'
import { Effect, Schema, Stream } from 'effect'
import { ifThere } from '../store/db/if-there.ts'
import { atOneMoment } from '../store/db/one-moment.ts'
import { codeOf, DiskRefused, onDisk, wordsOf, type DatabaseTrouble } from '../store/db/trouble.ts'
import { ours } from './ours.ts'
import { dump, toolsInContainer, type PostgresTools } from './postgres-tools.ts'

const Kept = Schema.Struct({
  path: Schema.String.check(Schema.isPattern(/^(?!\.{1,2}\/)[\w.@|:-]+(?:\/[\w-]+)+$/)),
  size: Schema.Finite,
  print: Schema.String,
})
export const Backup = Schema.Struct({
  form: Schema.Literal(1),
  at: Schema.String,
  generation: Schema.String,
  database: Schema.Struct({ size: Schema.Finite, print: Schema.String }),
  files: Schema.Array(Kept),
})
export type Backup = typeof Backup.Type
export interface BackupOptions {
  readonly owner: string
  readonly files: string
  readonly to: string
  readonly tools?: PostgresTools
}
interface Printed {
  readonly size: number
  readonly print: string
}
export class CannotBackUp extends Schema.TaggedError<CannotBackUp, { readonly brand: unique symbol }>()(
  'CannotBackUp',
  {
    message: Schema.String,
    reason: Schema.Literals(['not_empty', 'no_backup', 'incomplete']),
  },
) {}
export const firstOf = (paths: readonly string[]): string =>
  `${paths.slice(0, 5).join(', ')}${paths.length > 5 ? ` and ${paths.length - 5} more` : ''}`
export const databaseFile = 'database.dump',
  filesFolder = 'files',
  listFile = 'backup.json'

const readBytes = ownData(Schema.instanceOf(Uint8Array))
export const printOfFile = (file: string): Effect.Effect<Printed, DiskRefused> =>
  Effect.suspend(() => {
    const hash = createHash('sha256')
    return Stream.fromAsyncIterable(
      createReadStream(file),
      (cause) => new DiskRefused({ message: wordsOf(cause), code: codeOf(cause), cause }),
    ).pipe(
      Stream.runFold(
        () => 0,
        (size, part) => {
          const bytes = readBytes(part)
          hash.update(bytes)
          return size + bytes.length
        },
      ),
      Effect.map((size) => ({ size, print: hash.digest('hex') })),
    )
  })
export const isFile = (path: string): Effect.Effect<boolean> =>
  Effect.map(
    ifThere(() => stat(path)),
    (its) => its !== undefined,
  )
const keep = Effect.fn('keep')(function* (
  from: string,
  to: string,
  path: string,
): Effect.fn.Return<typeof Kept.Type | undefined, DiskRefused> {
  const at = join(to, path)
  yield* onDisk(() => mkdir(dirname(at), { recursive: true }))
  if (!(yield* isFile(at))) {
    const isCopied = yield* ifThere(() => copyFile(join(from, path), `${at}.part`).then(() => true))
    if (isCopied !== true) return undefined
    yield* onDisk(() => rename(`${at}.part`, at))
  }
  return { path, ...(yield* printOfFile(at)) }
})
export const makeBackup = Effect.fn('makeBackup')(function* ({
  owner,
  files,
  to,
  tools = toolsInContainer(),
}: BackupOptions): Effect.fn.Return<Backup, CannotBackUp | DatabaseTrouble> {
  if (((yield* ifThere(() => readdir(to))) ?? []).length > 0)
    return yield* new CannotBackUp({
      reason: 'not_empty',
      message: `The folder ${to} is not empty. Name a new one for each backup`,
    })
  const half = `${to}.unfinished`,
    dumped = join(half, databaseFile)
  yield* onDisk(() => rm(half, { recursive: true, force: true }))
  yield* onDisk(() => mkdir(join(half, filesFolder), { recursive: true, mode: 0o700 }))
  for (let round = 1; ; round++) {
    yield* onDisk(() => rm(dumped, { force: true }))
    const now = yield* atOneMoment(owner, (moment) => Effect.as(dump(tools, owner, moment.snapshot, dumped), moment)),
      kept: (typeof Kept.Type)[] = [],
      missing: string[] = []
    for (const path of now.paths) {
      const its = yield* keep(files, join(half, filesFolder), path)
      if (its === undefined) missing.push(path)
      else kept.push(its)
    }
    if (missing.length > 0 && round < 3) continue
    if (missing.length > 0)
      return yield* new CannotBackUp({
        reason: 'incomplete',
        message: `There is no backup: files that the database mentions are not in ${files}: ${firstOf(missing)}. Put them back from an earlier backup, then start again. What could be copied is in ${half}`,
      })
    const backup: Backup = {
      form: 1,
      at: now.at.toISOString(),
      generation: now.generation,
      database: yield* printOfFile(dumped),
      files: kept,
    }
    yield* onDisk(() => writeFile(join(half, listFile), JSON.stringify(backup), { mode: 0o600, flush: true }))
    yield* onDisk(() => rm(to, { recursive: true, force: true }))
    yield* onDisk(() => rename(half, to))
    return backup
  }
})
export const readBackup = Effect.fn('readBackup')(function* (from: string): Effect.fn.Return<Backup, CannotBackUp> {
  const text = yield* ifThere(() => readFile(join(from, listFile), 'utf8'))
  if (text === undefined)
    return yield* new CannotBackUp({ reason: 'no_backup', message: `There is no finished backup in ${from}` })
  return yield* ours(Schema.decodeUnknownEffect(Schema.fromJsonString(Backup))(text))
})
