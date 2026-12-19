import { copyFile, mkdir } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { freshCopy, removeCopy } from '../closed/fresh-copy.ts'
import { must } from '../closed/programs.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { readChange } from './change.ts'
import { judgedByItsCases, mayBeAdded } from './protected.data.ts'
import { fileOf, runTests, type Result, type Results } from './test-results.ts'

export type First = 'fails as it should' | 'not built yet' | 'passes already' | 'proves nothing'
export interface FirstRun { readonly name: string; readonly first: First; readonly why: string }
const ours = String.raw`["'](?:\.{0,2}/|@office/)[^"']*["']`
const notThere = [new RegExp(`Cannot find module ${ours}`), new RegExp(`Failed to resolve import ${ours}`), /does not provide an export named/, /\S+ is not a (function|constructor)\b/, /\bhas no edit called\b/, /No known conditions for "\.\/[^"]*" specifier in "@office\//] as const
const surroundings = /ECONNREFUSED|ECONNRESET|EPERM|EACCES|ENOSPC|timed out|The test runner stopped|password authentication|too many clients/

export function firstOf({ state, says }: Result): Pick<FirstRun, 'first' | 'why'> {
  const line = says.split('\n').find((one) => one.trim() !== '')?.trim().slice(0, 300) ?? ''
  if (state === 'passed') return { first: 'passes already', why: 'It passes without the work, so it shows nothing' }
  if (surroundings.test(says)) return { first: 'proves nothing', why: `The surroundings are broken: ${line}` }
  if (line.startsWith('AssertionError: ')) return { first: 'fails as it should', why: line }
  return notThere.some((missing) => missing.test(line)) ? { first: 'not built yet', why: line } : { first: 'proves nothing', why: `It stopped before it compared anything: ${line}` }
}
interface Wanted { readonly repository: string; readonly base: string; readonly change: string; readonly only?: readonly string[]; readonly allowed: Allowed; readonly workers?: number }
export interface Firsts { readonly cases: readonly FirstRun[]; readonly control: 'sound' | 'nothing to compare with' | { readonly broken: string } }
const packageOf = (path: string): string => path.split('/').slice(0, path.startsWith('packages/checks/') ? 4 : 2).join('/')

export async function firstRuns({ repository, base, change, only, allowed, workers = 2 }: Wanted): Promise<Firsts> {
  const { files, patch } = await readChange({ repository, base, change }), cases = files.filter((file) => file.how !== 'removed' && judgedByItsCases.test(file.path) && (only === undefined || only.includes(file.path))).map((file) => file.path)
  if (cases.length === 0) return { cases: [], control: 'nothing to compare with' }
  const place = await freshCopy({ repository, commit: base }), helpers = files.filter((file) => file.how !== 'removed' && mayBeAdded.some((may) => may.test(file.path))).map((file) => file.path)
  try {
    const there = (await must('git', ['ls-files'], { in: place.folder })).split('\n').filter((path) => judgedByItsCases.test(path)), besides = [...new Set(cases.map(packageOf))].map((folder) => there.filter((path) => packageOf(path) === folder && !cases.includes(path)).slice(0, 3)), controls = besides.flat()
    const sound: Results = await runTests(place, { files: controls, workers, allowed }), known = await runTests(place, { files: cases.filter((path) => there.includes(path)), workers, allowed }), passes = new Set([...sound].filter(([, { state }]) => state === 'passed').map(([name]) => fileOf(name))), stuck = besides.find((some) => some.length > 0 && !some.some((path) => passes.has(path)))
    if (stuck !== undefined) return { cases: [], control: { broken: [...sound].filter(([name]) => stuck.includes(fileOf(name))).map(([name, { says }]) => `${name}: ${says.split('\n')[0] ?? ''}`).join('; ') } }
    const from = await freshCopy({ repository, commit: base })
    try {
      await must('git', ['apply', '--whitespace=nowarn', '-'], { in: from.folder, says: patch })
      for (const path of new Set([...cases, ...helpers])) { await mkdir(dirname(join(place.folder, path)), { recursive: true }); await copyFile(join(from.folder, path), join(place.folder, path)) }
    } finally { await removeCopy(from) }
    const ran = await runTests(place, { files: cases, workers, allowed })
    return { control: controls.length === 0 ? 'nothing to compare with' : 'sound', cases: [...ran].filter(([name]) => !known.has(name) || name === fileOf(name)).map(([name, result]) => ({ name, ...firstOf(result) })) }
  } finally { await removeCopy(place) }
}
