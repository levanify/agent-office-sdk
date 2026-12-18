import type { Place } from '../closed/fresh-copy.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { lintProblems, newProblems, typeProblems } from '../gate/code-problems.ts'
import { fileOf, runTests } from '../gate/test-results.ts'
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
export async function noticedBefore(planted: Place, healthy: Place, { faults, allowed, workers, tell }: Wanted): Promise<readonly string[]> {
  for (const fault of faults) await plant(planted, fault)
  const types = newProblems(await typeProblems(healthy), await typeProblems(planted)), lint = newProblems(await lintProblems(healthy), await lintProblems(planted))
  const sick = [...await runTests(planted, { files: 'all', workers, allowed })], fails = sick.filter(([, r]) => r.state !== 'passed').map(([name]) => name), files = [...new Set(fails.map(fileOf))]
  tell(`${sick.length - fails.length} cases pass with all faults planted at once. ${files.length} files with others are run again, without the faults and with them`)
  const without = await runTests(healthy, { files, workers: 1, allowed }), again = await runTests(planted, { files, workers: 1, allowed })
  return [...[...types, ...lint].map((p) => `${p.file}: ${p.says}`), ...[...without].filter(([name, r]) => r.state === 'passed' && again.get(name)?.state !== 'passed').map(([name]) => `${name}: ${(again.get(name)?.says ?? 'it is gone').split('\n')[0]?.slice(0, 200) ?? ''}`)]
}
