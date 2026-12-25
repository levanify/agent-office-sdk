import { constants, copyFile, mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { makeAccounts, migrate, ownMigrations } from '../store/db/migrate.ts'
import { atOneMoment } from '../store/db/one-moment.ts'
import { outsideListIn, type Doubt, type OutsidePlace } from '../store/db/outside-list.ts'
import {
  accessIn,
  closeRestored,
  dropBefore,
  dropStandby,
  emptyDatabaseBeside,
  generationIn,
  migrationsIn,
  putInPlace,
  stateOf,
} from '../store/db/restored.ts'
import { knownIn } from '../store/db/taken-away.ts'
import { databaseFile, filesFolder, firstOf, ifThere, printOfFile, readBackup } from './backup.ts'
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
export class CannotRestore extends Error {
  readonly reason: 'damaged' | 'incomplete' | 'in_use' | 'newer' | 'no_folder' | 'not_known'
  constructor(reason: CannotRestore['reason'], says: string) {
    super(says)
    this.reason = reason
  }
}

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
async function nextGeneration(file: string, known: readonly (string | undefined)[]): Promise<string> {
  const next = `g${Math.max(...[...known, await ifThere(readFile(file, 'utf8'))].map(numberOf)) + 1}`
  await mkdir(dirname(file), { recursive: true })
  await writeFile(`${file}.part`, next, { flush: true })
  await rename(`${file}.part`, file)
  return next
}
async function everyFile(folder: string, go: (path: string, from: string) => Promise<void>): Promise<number> {
  const entries = ((await ifThere(readdir(folder, { recursive: true, withFileTypes: true }))) ?? []).filter((e) =>
    e.isFile(),
  )
  for (const entry of entries) {
    const at = join(entry.parentPath, entry.name)
    await go(at.slice(resolve(folder).length + 1), at)
  }
  return entries.length
}
async function keepFilesOf(files: string, kept: string): Promise<void> {
  await everyFile(resolve(files), async (path, from) => {
    const to = join(kept, path)
    await mkdir(dirname(to), { recursive: true })
    await copyFile(from, to, constants.COPYFILE_FICLONE)
  })
}
const whatItMeans = (at: string, hasDatabase: boolean): string => {
  const since = `since ${at.slice(0, 16).replace('T', ' ')} UTC`
  return hasDatabase
    ? ` The database that is here now still knows who has lost access, and this is looked at. But files that were deleted for good ${since} come back`
    : ` If you go on, whoever lost access ${since} can get in again, and files that were deleted for good come back. Nobody can tell you who and which`
}
export async function restoreBackup({
  owner,
  password,
  files,
  generationFile,
  from,
  outside,
  keepAccessOfBackup = false,
  openWithoutKnowing = false,
  tools = toolsInContainer(),
}: RestoreOptions): Promise<Restored> {
  const backup = await readBackup(from),
    stamp = new Date().toISOString().replace(/\D/g, '').slice(0, 14),
    kept = `${resolve(files)}-before-${stamp}`
  for (const { name, its } of [
    { name: databaseFile, its: backup.database },
    ...backup.files.map((f) => ({ name: join(filesFolder, f.path), its: f })),
  ]) {
    const found = await ifThere(printOfFile(join(from, name)))
    if (found?.print !== its.print)
      throw new CannotRestore(
        'damaged',
        `${name} in this backup is ${found === undefined ? 'missing' : 'damaged'}. Nothing was changed. Use another backup`,
      )
  }
  const state = await stateOf(owner)
  if (state === 'in use')
    throw new CannotRestore(
      'in_use',
      'A server still uses this database. Nothing was changed. Stop the server, then start again',
    )
  await makeAccounts(owner, password)
  const standby = await emptyDatabaseBeside(owner, stamp)
  try {
    await load(tools, standby.owner, join(from, databaseFile))
    const has = new Set(backup.files.map((f) => f.path)),
      missing = (await atOneMoment(standby.owner, (moment) => Promise.resolve(moment.paths))).filter(
        (path) => !has.has(path),
      )
    if (missing.length > 0)
      throw new CannotRestore(
        'incomplete',
        `This backup is without files that its database mentions: ${firstOf(missing)}. Nothing was changed. Use another backup`,
      )
    const ours = new Set(await ownMigrations()),
      later = (await migrationsIn(standby.owner)).filter((name) => !ours.has(name))
    if (later.length > 0)
      throw new CannotRestore(
        'newer',
        'This backup was made by a newer version of the server. Nothing was changed. Install that version first',
      )
    await migrate(standby.owner, password)
    const { entries, last, doubts } = await outsideListIn(outside).since(await knownIn(standby.owner)),
      notKnown = doubts.map((doubt) => unknown[doubt])
    if (notKnown.length > 0 && !keepAccessOfBackup && !openWithoutKnowing)
      throw new CannotRestore(
        'not_known',
        `${notKnown.join('.\n')}.\nNothing was changed.${whatItMeans(backup.at, state === 'free')}`,
      )
    const generation = await nextGeneration(generationFile, [
      backup.generation,
      state === 'free' ? await generationIn(owner) : undefined,
    ])
    const compares = state === 'free' && !keepAccessOfBackup,
      closed = await closeRestored(standby.owner, generation, compares ? await accessIn(owner) : undefined, {
        last,
        entries: keepAccessOfBackup ? [] : entries,
      })
    if (state === 'free') await keepFilesOf(files, kept)
    const needed = new Set(await atOneMoment(standby.owner, (moment) => Promise.resolve(moment.paths))),
      stored = backup.files.filter((f) => needed.has(f.path))
    for (const { path, print } of stored) {
      const at = join(files, path)
      if ((await ifThere(stat(at))) !== undefined && (await printOfFile(at)).print === print) continue
      await mkdir(dirname(at), { recursive: true })
      await copyFile(join(from, filesFolder, path), `${at}.part`)
      await rename(`${at}.part`, at)
    }
    const database = await putInPlace(owner, standby, stamp)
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
  } catch (error) {
    await dropStandby(owner, standby)
    throw error
  }
}

export async function forgetBefore(
  owner: string,
  files: string,
): Promise<{ readonly databases: readonly string[]; readonly folders: readonly string[] }> {
  const all = dirname(resolve(files)),
    start = `${basename(resolve(files))}-before-`,
    folders = (await readdir(all))
      .filter((name) => name.startsWith(start) && /^\d{14}$/.test(name.slice(start.length)))
      .map((name) => join(all, name)),
    databases = await dropBefore(owner)
  for (const folder of folders) await rm(folder, { recursive: true })
  return { databases, folders }
}
