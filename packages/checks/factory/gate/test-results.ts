import { readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import type { Place } from '../closed/fresh-copy.ts'
import { runClosed, type Allowed } from '../closed/run-closed.ts'

export interface Result { readonly state: 'passed' | 'failed' | 'could not run'; readonly says: string }
export type Results = ReadonlyMap<string, Result>
interface Wanted { readonly files: readonly string[] | 'all'; readonly related?: boolean; readonly workers?: number; readonly allowed: Allowed }

const Told = z.object({ testResults: z.array(z.object({ name: z.string(), status: z.string(), message: z.string().default(''), assertionResults: z.array(z.object({ fullName: z.string(), status: z.string(), failureMessages: z.array(z.string()).nullish() })) })) })
export const nameOf = (file: string, name: string): string => `${file} > ${name}`
export const fileOf = (name: string): string => name.split(' > ')[0] ?? name

function read(text: string, folder: string): Results {
  const results = new Map<string, Result>(), worse = (name: string, result: Result): void => { if (results.get(name)?.state !== 'failed') results.set(name, result) }
  for (const { name, status, message, assertionResults } of Told.parse(JSON.parse(text)).testResults) {
    const file = name.slice(name.indexOf(folder) + folder.length + 1), stuck = status !== 'passed' && !assertionResults.some((r) => r.status === 'failed')
    if (stuck) results.set(file, { state: 'could not run', says: message })
    for (const { fullName, status: state, failureMessages } of assertionResults) worse(nameOf(file, fullName), { state: state === 'passed' ? 'passed' : state === 'failed' ? 'failed' : 'could not run', says: failureMessages?.join('\n') ?? message })
  }
  return results
}
export async function runTests(place: Place, { files, related = false, workers = 3, allowed }: Wanted): Promise<Results> {
  if (files !== 'all' && files.length === 0) return new Map()
  const told = '.closed/results.json', at = join(place.folder, told)
  await rm(at, { force: true })
  const which = related && files !== 'all' ? ['related', ...files, '--run', '--passWithNoTests'] : ['run', ...(files === 'all' ? [] : files)]
  const ran = await runClosed(place, ['node', 'node_modules/vitest/vitest.mjs', ...which, `--maxWorkers=${workers}`, '--reporter=json', `--outputFile=${told}`], { minutes: 45, ...allowed })
  const text = await readFile(at, 'utf8').catch((error: unknown) => { if (String(error).includes('ENOENT')) return undefined; throw error })
  if (text === undefined) return new Map([['the test runner', { state: 'could not run', says: ran.tookTooLong ? 'It took too long and was stopped' : ran.out.slice(-1_500) }]])
  return read(text, place.folder)
}
