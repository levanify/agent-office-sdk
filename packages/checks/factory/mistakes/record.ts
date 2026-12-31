import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { namesIn } from '../closed/if-there.ts'
import { entriesFolder } from '../gate/protected.data.ts'
import { Entry } from './entry.ts'

export interface Kept {
  readonly name: string
  readonly entry: Entry
}
export async function readRecord(repository: string): Promise<readonly Kept[]> {
  const folder = join(repository, entriesFolder),
    names = await namesIn(folder)
  return Promise.all(
    names
      .filter((name) => name.endsWith('.json'))
      .sort()
      .map(async (name) => ({
        name,
        entry: Schema.decodeUnknownSync(Entry)(JSON.parse(await readFile(join(folder, name), 'utf8'))),
      })),
  )
}
