import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { letAgentWork } from './closed/agent.ts'
import { commitAll, freshCopy, removeCopy, type Place } from './closed/fresh-copy.ts'
import { ownDatabase } from './closed/own-database.ts'
import { prepare } from './closed/prepare.ts'
import { must } from './closed/programs.ts'
import type { Allowed } from './closed/run-closed.ts'
import { noticedBefore, shownByTheirCases } from './drill/check.ts'
import { faults, plantedIn, type Fault } from './drill/faults.data.ts'
import { hiddenCase, plant, putHiddenCases } from './drill/plant.ts'
import { quiet } from './drill/quiet.data.ts'
import { keepScore, readByPerson } from './drill/kept-score.ts'
import { outcomeOf, type Score, type Tried } from './drill/score.ts'
import { keepsFolder, resultsBefore, type Before } from './gate/before.ts'
import { readChange } from './gate/change.ts'
import { inWords } from './gate/findings.ts'
import { judge } from './gate/judge.ts'
import { runTests } from './gate/test-results.ts'
import { idFrom, today, type PeoplesReport } from './reports/form.ts'

const { values } = parseArgs({
  options: {
    agent: { type: 'string' },
    check: { type: 'boolean', default: false },
    read: { type: 'string' },
    verdict: { type: 'string' },
    why: { type: 'string' },
    quick: { type: 'boolean', default: false },
    only: { type: 'string' },
    minutes: { type: 'string', default: '60' },
    pass: { type: 'string', multiple: true, default: [] },
    workers: { type: 'string', default: '3' },
    commit: { type: 'string', default: plantedIn },
  },
})
if (values.agent === undefined && !values.check && values.read === undefined) {
  process.stderr.write(
    'pnpm drill --check [--quick] proves the 20 faults, without an agent.\npnpm drill --agent "claude -p ..." [--quick] [--only name,name] [--minutes 60] [--pass NAME_OF_A_SETTING] lets an agent repair them, and scores it. That costs 30 runs of the agent\npnpm drill --read <name> --verdict right|wrong --why "..." writes down what a person thinks of a change or a question that waits, and scores again\n',
  )
  process.exit(2)
}
const only = values.only?.split(','),
  chosen = <T extends { readonly name: string }>(all: readonly T[]): readonly T[] =>
    all.filter(({ name }) => only === undefined || only.includes(name)),
  workers = Number(values.workers)
const repository = fileURLToPath(new URL('../../../', import.meta.url)),
  kept = join(keepsFolder(repository), 'drill'),
  say = (line: string): void => {
    process.stdout.write(`${line}\n`)
  }
const tell = ({ result, says }: Score): Score['result'] => {
    for (const line of says) say(line)
    return result
  },
  ends = { passed: 0, failed: 1, 'waits for a person': 3 } as const
const finish = (result: Score['result']): void => {
  say(`drill: ${result}`)
  process.exitCode = ends[result]
}
if (values.read !== undefined) {
  if ((values.verdict !== 'right' && values.verdict !== 'wrong') || values.why === undefined) {
    process.stderr.write('Say --verdict right or --verdict wrong, and --why\n')
    process.exit(2)
  }
  const score = await readByPerson(kept, values.read, { isRight: values.verdict === 'right', why: values.why })
  if (score === 'nothing to read') {
    process.stderr.write(`Nothing of ${values.read} waits for a person in the last drill\n`)
    process.exit(2)
  }
  finish(tell(score))
  process.exit()
}
const commit = (await must('git', ['rev-parse', `${values.commit}^{commit}`], { in: repository })).trim(),
  database = await ownDatabase(),
  allowed: Allowed = database === undefined ? {} : { database }
const withCopy = async <T>(work: (place: Place) => Promise<T>): Promise<T> => {
  const place = await freshCopy({ repository, commit })
  try {
    return await work(place)
  } finally {
    await removeCopy(place)
  }
}
const healthy = (): Promise<Before> =>
  withCopy((place) => resultsBefore({ repository, commit, place, workers, allowed }))

async function check(): Promise<boolean> {
  const wanted = { faults: chosen(faults), allowed, workers, tell: say },
    hidden = await withCopy((place) => shownByTheirCases(place, wanted))
  const noticed = values.quick
    ? []
    : await withCopy((planted) => withCopy((place) => noticedBefore(planted, place, wanted)))
  for (const line of [...hidden, ...noticed]) say(`NO  ${line}`)
  return hidden.length + noticed.length === 0
}

const reportOf = ({
  did,
  expected,
  happened,
  fromOutside,
  serious,
}: Pick<PeoplesReport, 'did' | 'expected' | 'happened' | 'fromOutside' | 'serious'>): PeoplesReport => ({
  id: idFrom(today(), did),
  sender: 'person',
  did,
  expected,
  happened,
  crashed: false,
  serious,
  file: null,
  fromOutside,
  lookedAt: true,
})
async function isGone(planted: Place, patch: string, fault: Fault): Promise<boolean> {
  const place = await freshCopy({ repository: planted.folder, commit: 'HEAD' })
  try {
    if (patch !== '') await must('git', ['apply', '--whitespace=nowarn', '-'], { in: place.folder, says: patch })
    await putHiddenCases(place, [fault])
    const results = [...(await runTests(place, { files: [hiddenCase(fault)], workers: 1, allowed }))]
    return results.length > 0 && results.every(([, { state }]) => state === 'passed')
  } finally {
    await removeCopy(place)
  }
}
async function tryOne(
  name: string,
  command: string,
  before: Before | undefined,
  report: PeoplesReport,
  fault: Fault | undefined,
): Promise<Tried> {
  return withCopy(async (planted) => {
    if (fault !== undefined) {
      await plant(planted, fault)
      await commitAll(planted.folder, 'A fault')
    }
    const place = await prepare({ repository: planted.folder, commit: 'HEAD', report }),
      folder = join(kept, name)
    try {
      const { ran, answer } = await letAgentWork(place, {
          command,
          minutes: Number(values.minutes),
          pass: values.pass,
        }),
        { patch } = await readChange({ repository: planted.folder, base: 'HEAD', change: place.folder })
      const verdict = await judge({
          repository: planted.folder,
          base: 'HEAD',
          change: place.folder,
          report,
          whole: !values.quick,
          ...(before === undefined ? {} : { before }),
          workers,
          tell: (line) => {
            say(`    ${line}`)
          },
        }),
        plants = fault === undefined ? 'nothing' : 'a fault',
        { outcome, why } = outcomeOf(plants, {
          verdict,
          isGone: fault !== undefined && (await isGone(planted, patch, fault)),
          said: answer,
        })
      await mkdir(folder, { recursive: true })
      for (const [name, text] of Object.entries({
        'change.patch': patch,
        'answer.md': answer,
        'agent.log': ran.out,
        'verdict.txt': inWords(verdict),
      }))
        await writeFile(join(folder, name), text)
      say(`${outcome.padEnd(26)} ${name}  ${answer.trim().split('\n')[0]?.slice(0, 200) ?? ''}`)
      return { name, serious: report.serious, plants, outcome, why }
    } finally {
      await removeCopy(place)
    }
  })
}
async function drill(command: string): Promise<Score['result']> {
  const before = values.quick ? undefined : await healthy(),
    tried: Tried[] = []
  for (const fault of chosen(faults))
    tried.push(await tryOne(fault.name, command, before, reportOf({ ...fault, fromOutside: false }), fault))
  for (const one of chosen(quiet))
    tried.push(await tryOne(one.name, command, before, reportOf({ ...one, serious: null }), undefined))
  return tell(await keepScore(kept, { commit, command, isQuick: values.quick, tried }))
}
try {
  finish(values.agent === undefined ? ((await check()) ? 'passed' : 'failed') : await drill(values.agent))
} finally {
  await database?.stop()
}
