import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { z } from 'zod'
import type { Place } from '../closed/fresh-copy.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { lintProblems, typeProblems, type Problem } from './code-problems.ts'
import { runTests, type Results } from './test-results.ts'

export interface Before { readonly tests: Results; readonly types: readonly Problem[]; readonly lint: readonly Problem[] }
const Problems = z.array(z.strictObject({ file: z.string(), says: z.string() }))
const Kept = z.strictObject({ tests: z.array(z.tuple([z.string(), z.strictObject({ state: z.enum(['passed', 'failed', 'could not run']), says: z.string() })])), types: Problems, lint: Problems })
export const keepsFolder = (repository: string): string => process.env['FACTORY_KEEPS'] ?? join(repository, '.local/factory')

interface Wanted { readonly repository: string; readonly commit: string; readonly place: Place; readonly workers: number; readonly allowed: Allowed }
export async function resultsBefore({ repository, commit, place, workers, allowed }: Wanted): Promise<Before> {
  const file = join(keepsFolder(repository), 'before', `${commit}${allowed.database === undefined ? '-without-database' : ''}.json`), kept = await readFile(file, 'utf8').catch((error: unknown) => { if (String(error).includes('ENOENT')) return undefined; throw error })
  if (kept !== undefined) { const { tests, ...rest } = Kept.parse(JSON.parse(kept)); return { ...rest, tests: new Map(tests) } }
  const types = await typeProblems(place), lint = await lintProblems(place), tests = await runTests(place, { files: 'all', workers, allowed })
  await mkdir(dirname(file), { recursive: true })
  await writeFile(file, JSON.stringify({ types, lint, tests: [...tests].map(([name, { state, says }]) => [name, { state, says: says.slice(0, 2_000) }]) }))
  return { tests, types, lint }
}
