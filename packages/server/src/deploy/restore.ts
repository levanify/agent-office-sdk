import { constants, copyFile, mkdir, readdir, readFile, rename, stat, writeFile } from 'node:fs/promises'
import { dirname, join, resolve } from 'node:path'
import { makeAccounts, migrate, ownMigrations } from '../store/db/migrate.ts'
import { atOneMoment } from '../store/db/one-moment.ts'
import { accessIn, closeRestored, dropStandby, emptyDatabaseBeside, generationIn, migrationsIn, putInPlace, stateOf } from '../store/db/restored.ts'
import { databaseFile, filesFolder, firstOf, ifThere, printOfFile, readBackup } from './backup.ts'
import { load, toolsInContainer, type PostgresTools } from './postgres-tools.ts'

export interface RestoreOptions { readonly owner: string; readonly password: string; readonly files: string; readonly generationFile: string; readonly from: string; readonly keepAccessOfBackup?: boolean; readonly tools?: PostgresTools }
export interface Restored {
  readonly backupOf: string
  readonly generation: string
  readonly files: number
  readonly sessionsEnded: number
  readonly accessSince: 'taken away again' | 'not looked at' | 'no database to compare with'
  readonly takenAgain: number
  readonly withoutAdministrator: readonly string[]
  readonly before: { readonly database: string; readonly files: string } | undefined
}
export class CannotRestore extends Error {
  readonly reason: 'damaged' | 'incomplete' | 'in_use' | 'newer' | 'no_folder'
  constructor(reason: CannotRestore['reason'], says: string) { super(says); this.reason = reason }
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
  const entries = (await ifThere(readdir(folder, { recursive: true, withFileTypes: true })) ?? []).filter((e) => e.isFile())
  for (const entry of entries) { const at = join(entry.parentPath, entry.name); await go(at.slice(resolve(folder).length + 1), at) }
  return entries.length
}
async function keepFilesOf(files: string, kept: string): Promise<void> {
  await everyFile(resolve(files), async (path, from) => {
    const to = join(kept, path)
    await mkdir(dirname(to), { recursive: true })
    await copyFile(from, to, constants.COPYFILE_FICLONE)
  })
}
export async function restoreBackup({ owner, password, files, generationFile, from, keepAccessOfBackup = false, tools = toolsInContainer() }: RestoreOptions): Promise<Restored> {
  const backup = await readBackup(from), stamp = new Date().toISOString().replace(/\D/g, '').slice(0, 14), kept = `${resolve(files)}-before-${stamp}`
  for (const { name, its } of [{ name: databaseFile, its: backup.database }, ...backup.files.map((f) => ({ name: join(filesFolder, f.path), its: f }))]) {
    const found = await ifThere(printOfFile(join(from, name)))
    if (found?.print !== its.print) throw new CannotRestore('damaged', `${name} in this backup is ${found === undefined ? 'missing' : 'damaged'}. Nothing was changed. Use another backup`)
  }
  const state = await stateOf(owner)
  if (state === 'in use') throw new CannotRestore('in_use', 'A server still uses this database. Nothing was changed. Stop the server, then start again')
  await makeAccounts(owner, password)
  const standby = await emptyDatabaseBeside(owner, stamp)
  try {
    await load(tools, standby.owner, join(from, databaseFile))
    const has = new Set(backup.files.map((f) => f.path)), missing = (await atOneMoment(standby.owner, (moment) => Promise.resolve(moment.paths))).filter((path) => !has.has(path))
    if (missing.length > 0) throw new CannotRestore('incomplete', `This backup is without files that its database mentions: ${firstOf(missing)}. Nothing was changed. Use another backup`)
    const ours = new Set(await ownMigrations()), later = (await migrationsIn(standby.owner)).filter((name) => !ours.has(name))
    if (later.length > 0) throw new CannotRestore('newer', 'This backup was made by a newer version of the server. Nothing was changed. Install that version first')
    await migrate(standby.owner, password)
    const generation = await nextGeneration(generationFile, [backup.generation, state === 'free' ? await generationIn(owner) : undefined])
    const compares = state === 'free' && !keepAccessOfBackup, closed = await closeRestored(standby.owner, generation, compares ? await accessIn(owner) : undefined)
    if (state === 'free') await keepFilesOf(files, kept)
    for (const { path, print } of backup.files) {
      const at = join(files, path)
      if (await ifThere(stat(at)) !== undefined && (await printOfFile(at)).print === print) continue
      await mkdir(dirname(at), { recursive: true })
      await copyFile(join(from, filesFolder, path), `${at}.part`)
      await rename(`${at}.part`, at)
    }
    const database = await putInPlace(owner, standby, stamp)
    return {
      backupOf: backup.at, generation, files: backup.files.length, sessionsEnded: closed.sessions, takenAgain: closed.takenAgain, withoutAdministrator: closed.withoutAdministrator,
      accessSince: compares ? 'taken away again' : state === 'free' ? 'not looked at' : 'no database to compare with', before: database === undefined ? undefined : { database, files: kept },
    }
  } catch (error) {
    await dropStandby(owner, standby)
    throw error
  }
}
