import { mkdir, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { Schema } from 'effect'
import { taking } from '@office/core'
import type { Place } from '../closed/fresh-copy.ts'
import { readIfThere } from '../closed/if-there.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { lintProblems, typeProblems, type Problem } from './code-problems.ts'
import { runTests, type Results } from './test-results.ts'

export interface Before {
  readonly tests: Results
  readonly types: readonly Problem[]
  readonly lint: readonly Problem[]
}
const Problems = Schema.Array(taking({ file: Schema.String, says: Schema.String }))
const Kept = taking({
  tests: Schema.Array(
    Schema.Tuple([
      Schema.String,
      taking({ state: Schema.Literals(['passed', 'failed', 'could not run']), says: Schema.String }),
    ]),
  ),
  types: Problems,
  lint: Problems,
})
export const keepsFolder = (repository: string): string =>
  process.env['FACTORY_KEEPS'] ?? join(repository, '.local/factory')

interface Wanted {
  readonly repository: string
  readonly commit: string
  readonly place: Place
  readonly workers: number
  readonly allowed: Allowed
}
export async function resultsBefore({ repository, commit, place, workers, allowed }: Wanted): Promise<Before> {
  const file = join(
      keepsFolder(repository),
      'before',
      `${commit}${allowed.database === undefined ? '-without-database' : ''}.json`,
    ),
    kept = await readIfThere(file)
  if (kept !== undefined) {
    const { tests, ...rest } = Schema.decodeUnknownSync(Kept)(JSON.parse(kept))
    return { ...rest, tests: new Map(tests) }
  }
  const types = await typeProblems(place),
    lint = await lintProblems(place),
    tests = await runTests(place, { files: 'all', workers, allowed })
  await mkdir(dirname(file), { recursive: true })
  await writeFile(
    file,
    JSON.stringify({
      types,
      lint,
      tests: [...tests].map(([name, { state, says }]) => [name, { state, says: says.slice(0, 2_000) }]),
    }),
  )
  return { tests, types, lint }
}
