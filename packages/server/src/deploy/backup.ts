import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { copyFile, mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { Schema } from 'effect'
import { atOneMoment } from '../store/db/one-moment.ts'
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
export class CannotBackUp extends Error {
  readonly reason: 'not_empty' | 'no_backup' | 'incomplete'
  constructor(reason: CannotBackUp['reason'], says: string) {
    super(says)
    this.reason = reason
  }
}
export const firstOf = (paths: readonly string[]): string =>
  `${paths.slice(0, 5).join(', ')}${paths.length > 5 ? ` and ${paths.length - 5} more` : ''}`
export const databaseFile = 'database.dump',
  filesFolder = 'files',
  listFile = 'backup.json'

export async function printOfFile(file: string): Promise<{ readonly size: number; readonly print: string }> {
  const hash = createHash('sha256')
  let size = 0
  for await (const part of createReadStream(file)) {
    const bytes = Schema.decodeUnknownSync(Schema.instanceOf(Uint8Array))(part)
    hash.update(bytes)
    size += bytes.length
  }
  return { size, print: hash.digest('hex') }
}
export const ifThere = <T>(what: Promise<T>): Promise<T | undefined> =>
  what.catch((error: unknown) => {
    if (typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT') return undefined
    throw error
  })
async function keep(from: string, to: string, path: string): Promise<typeof Kept.Type | undefined> {
  const at = join(to, path)
  await mkdir(dirname(at), { recursive: true })
  if ((await ifThere(stat(at))) === undefined) {
    if ((await ifThere(copyFile(join(from, path), `${at}.part`).then(() => true))) !== true) return undefined
    await rename(`${at}.part`, at)
  }
  return { path, ...(await printOfFile(at)) }
}
export async function makeBackup({ owner, files, to, tools = toolsInContainer() }: BackupOptions): Promise<Backup> {
  if (((await ifThere(readdir(to))) ?? []).length > 0)
    throw new CannotBackUp('not_empty', `The folder ${to} is not empty. Name a new one for each backup`)
  const half = `${to}.unfinished`,
    dumped = join(half, databaseFile)
  await rm(half, { recursive: true, force: true })
  await mkdir(join(half, filesFolder), { recursive: true, mode: 0o700 })
  for (let round = 1; ; round++) {
    await rm(dumped, { force: true })
    const now = await atOneMoment(owner, async (moment) => {
        await dump(tools, owner, moment.snapshot, dumped)
        return moment
      }),
      kept: (typeof Kept.Type)[] = [],
      missing: string[] = []
    for (const path of now.paths) {
      const its = await keep(files, join(half, filesFolder), path)
      if (its === undefined) missing.push(path)
      else kept.push(its)
    }
    if (missing.length > 0 && round < 3) continue
    if (missing.length > 0)
      throw new CannotBackUp(
        'incomplete',
        `There is no backup: files that the database mentions are not in ${files}: ${firstOf(missing)}. Put them back from an earlier backup, then start again. What could be copied is in ${half}`,
      )
    const backup: Backup = {
      form: 1,
      at: now.at.toISOString(),
      generation: now.generation,
      database: await printOfFile(dumped),
      files: kept,
    }
    await writeFile(join(half, listFile), JSON.stringify(backup), { mode: 0o600, flush: true })
    await rm(to, { recursive: true, force: true })
    await rename(half, to)
    return backup
  }
}
export const readBackup = async (from: string): Promise<Backup> => {
  const text = await ifThere(readFile(join(from, listFile), 'utf8'))
  if (text === undefined) throw new CannotBackUp('no_backup', `There is no finished backup in ${from}`)
  return Schema.decodeUnknownSync(Backup)(JSON.parse(text))
}
