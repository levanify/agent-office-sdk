import { rm } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import type { Place } from '../closed/fresh-copy.ts'
import { readIfThere } from '../closed/if-there.ts'
import { runClosed, type Allowed } from '../closed/run-closed.ts'
import { testsThatDriveChrome } from './protected.data.ts'

export interface Result { readonly state: 'passed' | 'failed' | 'could not run'; readonly says: string }
export type Results = ReadonlyMap<string, Result>
interface Wanted { readonly files: readonly string[] | 'all'; readonly related?: boolean; readonly leaveOut?: ReadonlySet<string>; readonly workers?: number; readonly allowed: Allowed }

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
const forEachWorker = 5, ownTests = 'packages/checks/src/factory/'
async function allTests(place: Place, allowed: Allowed): Promise<readonly string[]> {
  const { code, out } = await runClosed(place, ['node', 'node_modules/vitest/vitest.mjs', 'list', '--filesOnly'], allowed), files = out.split('\n').filter((line) => /^\S+\.(test|cases)\.tsx?$/.test(line) && ![ownTests, testsThatDriveChrome].some((folder) => line.startsWith(folder)))
  if (code !== 0 || files.length === 0) throw new Error(`The list of tests could not be made: ${out.slice(-1_500)}`)
  return files.sort()
}
export async function runTests(place: Place, wanted: Wanted): Promise<Results> {
  const { files, related = false, workers = 3 } = wanted, atOnce = workers * forEachWorker
  if (files !== 'all' && (related || files.length === 0)) return files.length === 0 ? new Map() : runSome(place, files, related, wanted)
  const all = files !== 'all' ? files : (await allTests(place, wanted.allowed)).filter((file) => wanted.leaveOut?.has(file) !== true), results: [string, Result][] = []
  for (let at = 0; at < all.length; at += atOnce) results.push(...await runSome(place, all.slice(at, at + atOnce), false, wanted))
  return new Map(results)
}
async function runSome(place: Place, files: readonly string[], related: boolean, { workers = 3, allowed }: Wanted): Promise<Results> {
  const told = '.closed/results.json', at = join(place.folder, told)
  await rm(at, { force: true })
  const which = related ? ['related', ...files, '--run', '--passWithNoTests'] : ['run', ...files]
  const ran = await runClosed(place, ['node', 'node_modules/vitest/vitest.mjs', ...which, '--pool=forks', `--maxWorkers=${workers}`, '--reporter=json', `--outputFile=${told}`], { minutes: 45, ...allowed }), text = await readIfThere(at)
  if (text !== undefined) return read(text, place.folder)
  if (related || files.length === 1) return new Map(files.map((file) => [file, { state: 'could not run', says: ran.tookTooLong ? 'It took too long and was stopped' : `The test runner stopped without a result: ${ran.out.slice(0, 700)} ${ran.out.slice(-700)}` }]))
  const middle = files.length >> 1
  return new Map([...await runSome(place, files.slice(0, middle), false, { files, allowed, workers }), ...await runSome(place, files.slice(middle), false, { files, allowed, workers })])
}
