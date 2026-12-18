import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { entriesFolder } from '../gate/protected.data.ts'
import { Entry } from './entry.ts'

export interface Kept { readonly name: string; readonly entry: Entry }
export async function readRecord(repository: string): Promise<readonly Kept[]> {
  const folder = join(repository, entriesFolder), names = await readdir(folder).catch((error: unknown) => { if (String(error).includes('ENOENT')) return []; throw error })
  return Promise.all(names.filter((name) => name.endsWith('.json')).sort().map(async (name) => ({ name, entry: Entry.parse(JSON.parse(await readFile(join(folder, name), 'utf8'))) })))
}
