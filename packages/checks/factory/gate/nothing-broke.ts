import type { Place } from '../closed/fresh-copy.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { askPerson, named, note, refuse, type Finding } from './findings.ts'
import { fileOf, runTests, type Results } from './test-results.ts'

const passed = (results: Results, name: string): boolean => results.get(name)?.state === 'passed'
export const broken = (before: Results, after: Results): readonly string[] => [...before.keys()].filter((name) => passed(before, name) && !passed(after, name))

export function neverPassed(before: Results): ReadonlySet<string> {
  const files = new Set([...before.keys()].map(fileOf))
  for (const [name, { state }] of before) if (state === 'passed') files.delete(fileOf(name))
  return files
}

interface Wanted { readonly base: Place; readonly changed: Place; readonly before: Results; readonly after: Results; readonly allowed: Allowed }
export async function judgeWhatBroke({ base, changed, before, after, allowed }: Wanted): Promise<readonly Finding[]> {
  const worse = broken(before, after), files = [...new Set(worse.map(fileOf))], could = [...before.values()].filter((r) => r.state === 'passed').length, notHere = [...new Set([...before].filter(([, r]) => r.state === 'could not run').map(([name]) => fileOf(name)))]
  const said = [note(`${could} cases passed before, and ${could - worse.length} of them pass now`), ...(notHere.length === 0 ? [] : [note(`${notHere.length} files cannot run in a closed place, with or without the change. Run them once somebody has read it:${named(notHere, 30)}`)])]
  if (worse.length === 0) return said
  const again = { files, workers: 1, allowed }, now = await runTests(changed, again), then = await runTests(base, again), real = worse.filter((name) => !passed(now, name) && passed(then, name)), unsteady = worse.filter((name) => !real.includes(name))
  return [...said,
    ...(real.length === 0 ? [] : [refuse(`${real.length} cases that passed before fail now:${named(real.map((name) => `${name}: ${(now.get(name)?.says ?? 'it is gone').split('\n')[0] ?? ''}`.slice(0, 400)))}`)]),
    ...(unsteady.length === 0 ? [] : [askPerson(`${unsteady.length} cases did not give the same answer twice. Run the gate again when the computer is quiet:${named(unsteady)}`)])]
}
