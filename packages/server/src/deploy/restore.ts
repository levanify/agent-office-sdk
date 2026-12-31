import { DateTime, Effect, Schema } from 'effect'
import { constants, copyFile, mkdir, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { makeAccounts, migrate, ownMigrations, type OtherDatabase } from '../store/db/migrate.ts'
import { atOneMoment } from '../store/db/one-moment.ts'
import { outsideListIn, type Doubt, type OutsidePlace } from '../store/db/outside-list.ts'
import {
  accessIn,
  closeRestored,
  dropBefore,
  dropStandby,
  type Standby,
  emptyDatabaseBeside,
  generationIn,
  migrationsIn,
  putInPlace,
  stateOf,
} from '../store/db/restored.ts'
import { knownIn } from '../store/db/taken-away.ts'
import { ifThere } from '../store/db/if-there.ts'
import { onDisk, type DatabaseTrouble, type DiskRefused } from '../store/db/trouble.ts'
import {
  databaseFile,
  filesFolder,
  firstOf,
  isFile,
  printOfFile,
  readBackup,
  type Backup,
  type CannotBackUp,
} from './backup.ts'
import { orUndo } from './or-undo.ts'
import { load, toolsInContainer, type PostgresTools } from './postgres-tools.ts'

export interface RestoreOptions {
  readonly owner: string
  readonly password: string
  readonly files: string
  readonly outside: OutsidePlace
  readonly generationFile: string
  readonly from: string
  readonly keepAccessOfBackup?: boolean
  readonly openWithoutKnowing?: boolean
  readonly tools?: PostgresTools
}
export interface Restored {
  readonly backupOf: string
  readonly generation: string
  readonly files: number
  readonly accessSince: 'taken away again' | 'not looked at' | 'no database to compare with'
  readonly takenAgain: number
  readonly filesDeletedAgain: number
  readonly notKnown: readonly string[]
  readonly before: { readonly database: string; readonly files: string } | undefined
}
export class CannotRestore extends Schema.TaggedError<CannotRestore, { readonly brand: unique symbol }>()(
  'CannotRestore',
  {
    message: Schema.String,
    reason: Schema.Literals(['damaged', 'incomplete', 'in_use', 'newer', 'no_folder', 'not_known']),
  },
) {}
const unknown: Readonly<Record<Doubt, string>> = {
  'no list':
    'There is no record of what was taken away. It is the file that the server writes whenever somebody loses access or a file is deleted for good',
  'another list':
    'The record of what was taken away does not continue from this backup. It is an older copy, or it belongs to another installation',
  'a gap': 'The record of what was taken away has a gap. A part of it is missing or was changed',
  'no end':
    'The record of what was taken away is missing its end. The server has written more entries than there are in it',
  'end not known':
    'The record of what was taken away can be read, and everything in it was looked at. But the note that says which entry was the last one is not here, so nobody can tell if later entries are missing',
}
const numberOf = (generation: string | undefined): number => Number(/^g(\d+)$/.exec(generation?.trim() ?? '')?.[1] ?? 0)
const nextGeneration = Effect.fn('nextGeneration')(function* (file: string, known: readonly (string | undefined)[]) {
  const next = `g${Math.max(...[...known, yield* ifThere(() => readFile(file, 'utf8'))].map(numberOf)) + 1}`
  yield* onDisk(() => mkdir(dirname(file), { recursive: true }))
  yield* onDisk(() => writeFile(`${file}.part`, next, { flush: true }))
  yield* onDisk(() => rename(`${file}.part`, file))
  return next
})
const everyFile = Effect.fn('everyFile')(function* (
  folder: string,
  go: (path: string, from: string) => Effect.Effect<void, DiskRefused>,
) {
  const entries = ((yield* ifThere(() => readdir(folder, { recursive: true, withFileTypes: true }))) ?? []).filter(
    (e) => e.isFile(),
  )
  for (const entry of entries) {
    const at = join(entry.parentPath, entry.name)
    yield* go(at.slice(resolve(folder).length + 1), at)
  }
  return entries.length
})
const keepFilesOf = Effect.fn('keepFilesOf')(function* (files: string, kept: string) {
  yield* everyFile(resolve(files), (path, from) =>
    Effect.gen(function* () {
      const to = join(kept, path)
      yield* onDisk(() => mkdir(dirname(to), { recursive: true }))
      yield* onDisk(() => copyFile(from, to, constants.COPYFILE_FICLONE))
    }),
  )
})
const whatItMeans = (at: string, hasDatabase: boolean): string => {
  const since = `since ${at.slice(0, 16).replace('T', ' ')} UTC`
  return hasDatabase
    ? ` The database that is here now still knows who has lost access, and this is looked at. But files that were deleted for good ${since} come back`
    : ` If you go on, whoever lost access ${since} can get in again, and files that were deleted for good come back. Nobody can tell you who and which`
}
interface BringingBack extends Required<RestoreOptions> {
  readonly backup: Backup
  readonly standby: Standby
  readonly stamp: string
  readonly state: 'not there' | 'empty' | 'free'
}
const bringBack = Effect.fn('bringBack')(function* ({
  owner,
  password,
  files,
  generationFile,
  from,
  outside,
  keepAccessOfBackup,
  openWithoutKnowing,
  tools,
  backup,
  standby,
  stamp,
  state,
}: BringingBack): Effect.fn.Return<Restored, CannotRestore | DatabaseTrouble | OtherDatabase> {
  const kept = `${resolve(files)}-before-${stamp}`
  yield* load(tools, standby.owner, join(from, databaseFile))
  const has = new Set(backup.files.map((f) => f.path)),
    missing = (yield* atOneMoment(standby.owner, (moment) => Effect.succeed(moment.paths))).filter(
      (path) => !has.has(path),
    )
  if (missing.length > 0)
    return yield* new CannotRestore({
      reason: 'incomplete',
      message: `This backup is without files that its database mentions: ${firstOf(missing)}. Nothing was changed. Use another backup`,
    })
  const ours = new Set(yield* ownMigrations()),
    later = (yield* migrationsIn(standby.owner)).filter((name) => !ours.has(name))
  if (later.length > 0)
    return yield* new CannotRestore({
      reason: 'newer',
      message: 'This backup was made by a newer version of the server. Nothing was changed. Install that version first',
    })
  yield* migrate(standby.owner, password)
  const { entries, last, doubts } = yield* outsideListIn(outside).since(yield* knownIn(standby.owner)),
    notKnown = doubts.map((doubt) => unknown[doubt])
  if (notKnown.length > 0 && !keepAccessOfBackup && !openWithoutKnowing)
    return yield* new CannotRestore({
      reason: 'not_known',
      message: `${notKnown.join('.\n')}.\nNothing was changed.${whatItMeans(backup.at, state === 'free')}`,
    })
  const generation = yield* nextGeneration(generationFile, [
    backup.generation,
    state === 'free' ? yield* generationIn(owner) : undefined,
  ])
  const compares = state === 'free' && !keepAccessOfBackup,
    closed = yield* closeRestored(standby.owner, generation, compares ? yield* accessIn(owner) : undefined, {
      last,
      entries: keepAccessOfBackup ? [] : entries,
    })
  if (state === 'free') yield* keepFilesOf(files, kept)
  const needed = new Set(yield* atOneMoment(standby.owner, (moment) => Effect.succeed(moment.paths))),
    stored = backup.files.filter((f) => needed.has(f.path))
  for (const { path, print } of stored) {
    const at = join(files, path)
    if ((yield* isFile(at)) && (yield* printOfFile(at)).print === print) continue
    yield* onDisk(() => mkdir(dirname(at), { recursive: true }))
    yield* onDisk(() => copyFile(join(from, filesFolder, path), `${at}.part`))
    yield* onDisk(() => rename(`${at}.part`, at))
  }
  const database = yield* putInPlace(owner, standby, stamp)
  return {
    backupOf: backup.at,
    generation,
    files: stored.length,
    notKnown: keepAccessOfBackup ? [] : notKnown,
    filesDeletedAgain: closed.filesDeletedAgain,
    takenAgain: closed.takenAgain,
    accessSince: keepAccessOfBackup ? 'not looked at' : compares ? 'taken away again' : 'no database to compare with',
    before: database === undefined ? undefined : { database, files: kept },
  }
})
export const restoreBackup = Effect.fn('restoreBackup')(function* ({
  owner,
  password,
  files,
  generationFile,
  from,
  outside,
  keepAccessOfBackup = false,
  openWithoutKnowing = false,
  tools = toolsInContainer(),
}: RestoreOptions): Effect.fn.Return<Restored, CannotBackUp | CannotRestore | DatabaseTrouble | OtherDatabase> {
  const backup = yield* readBackup(from),
    stamp = DateTime.formatIso(yield* DateTime.now)
      .replace(/\D/g, '')
      .slice(0, 14)
  for (const { name, its } of [
    { name: databaseFile, its: backup.database },
    ...backup.files.map((f) => ({ name: join(filesFolder, f.path), its: f })),
  ]) {
    const at = join(from, name),
      found = (yield* isFile(at)) ? yield* printOfFile(at) : undefined
    if (found?.print !== its.print)
      return yield* new CannotRestore({
        reason: 'damaged',
        message: `${name} in this backup is ${found === undefined ? 'missing' : 'damaged'}. Nothing was changed. Use another backup`,
      })
  }
  const state = yield* stateOf(owner)
  if (state === 'in use')
    return yield* new CannotRestore({
      reason: 'in_use',
      message: 'A server still uses this database. Nothing was changed. Stop the server, then start again',
    })
  yield* makeAccounts(owner, password)
  const standby = yield* emptyDatabaseBeside(owner, stamp)
  return yield* bringBack({
    owner,
    password,
    files,
    generationFile,
    from,
    outside,
    keepAccessOfBackup,
    openWithoutKnowing,
    tools,
    backup,
    standby,
    stamp,
    state,
  }).pipe(orUndo(dropStandby(owner, standby)))
})

export const forgetBefore = Effect.fn('forgetBefore')(function* (owner: string, files: string) {
  const all = dirname(resolve(files)),
    start = `${basename(resolve(files))}-before-`,
    folders = (yield* onDisk(() => readdir(all)))
      .filter((name) => name.startsWith(start) && /^\d{14}$/.test(name.slice(start.length)))
      .map((name) => join(all, name)),
    databases = yield* dropBefore(owner)
  for (const folder of folders) yield* onDisk(() => rm(folder, { recursive: true }))
  return { databases, folders }
})
