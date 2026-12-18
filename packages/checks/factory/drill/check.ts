import type { Place } from '../closed/fresh-copy.ts'
import type { Allowed } from '../closed/run-closed.ts'
import type { Before } from '../gate/before.ts'
import { lintProblems, newProblems, typeProblems } from '../gate/code-problems.ts'
import { broken, neverPassed } from '../gate/nothing-broke.ts'
import { runTests } from '../gate/test-results.ts'
import type { Fault } from './faults.data.ts'
import { hiddenCase, plant, putHiddenCases } from './plant.ts'

interface Wanted { readonly faults: readonly Fault[]; readonly allowed: Allowed; readonly workers: number; readonly tell: (line: string) => void }
export async function shownByTheirCases(place: Place, { faults, allowed, workers, tell }: Wanted): Promise<readonly string[]> {
  await putHiddenCases(place, faults)
  const healthy = await runTests(place, { files: faults.map(hiddenCase), workers, allowed }), wrong: string[] = []
  for (const fault of faults) {
    const file = hiddenCase(fault), heal = await plant(place, fault), sick = [...await runTests(place, { files: [file], workers: 1, allowed })].filter(([name]) => name.startsWith(file)), mine = [...healthy].filter(([name]) => name.startsWith(file))
    await heal()
    const passes = mine.length > 0 && mine.every(([, r]) => r.state === 'passed'), first = sick.find(([, r]) => r.state === 'failed')?.[1].says.split('\n')[0] ?? '', shows = first.startsWith('AssertionError: ')
    if (!passes || !shows) wrong.push(`${fault.name}: ${passes ? 'its case does not notice it' : 'its case fails without it'}. ${(passes ? sick : mine).map(([, r]) => r.says.slice(0, 300)).join(' ')}`)
    tell(`${passes && shows ? 'shown by its case' : 'NOT SHOWN        '}  ${fault.name}  ${first.slice(0, 160)}`)
  }
  return wrong
}
export async function noticedBefore(place: Place, before: Before, { faults, allowed, workers, tell }: Wanted): Promise<readonly string[]> {
  for (const fault of faults) await plant(place, fault)
  const types = newProblems(before.types, await typeProblems(place)), lint = newProblems(before.lint, await lintProblems(place)), worse = broken(before.tests, await runTests(place, { files: 'all', leaveOut: neverPassed(before.tests), workers, allowed }))
  const again = await runTests(place, { files: [...new Set(worse.map((name) => name.split(' > ')[0] ?? name))], workers: 1, allowed })
  const noticed = [...[...types, ...lint].map((p) => `${p.file}: ${p.says}`), ...worse.filter((name) => again.get(name)?.state !== 'passed')]
  tell(`${[...before.tests.values()].filter((r) => r.state === 'passed').length} cases passed before. With all faults planted at once, ${noticed.length} of the checks notice something`)
  return noticed
}
