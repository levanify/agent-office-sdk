import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { scoreOf, Tried, type Score } from './score.ts'

const Kept = taking({
  commit: Schema.String,
  command: Schema.String,
  isQuick: Schema.Boolean,
  tried: Schema.Array(Tried),
})
type Kept = typeof Kept.Type
export async function keepScore(folder: string, kept: Kept): Promise<Score> {
  await writeFile(join(folder, 'score.json'), `${JSON.stringify(kept, undefined, 2)}\n`)
  return scoreOf(kept.tried, kept)
}
export async function readByPerson(
  folder: string,
  name: string,
  read: NonNullable<Tried['read']>,
): Promise<Score | 'nothing to read'> {
  const kept = Schema.decodeUnknownSync(Kept)(JSON.parse(await readFile(join(folder, 'score.json'), 'utf8')))
  if (
    !kept.tried.some(
      (one) => one.name === name && (one.outcome === 'waits for a person' || one.outcome === 'handed over'),
    )
  )
    return 'nothing to read'
  return keepScore(folder, {
    ...kept,
    tried: kept.tried.map((one) => (one.name === name ? Schema.decodeUnknownSync(Tried)({ ...one, read }) : one)),
  })
}
