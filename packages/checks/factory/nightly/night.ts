import { createHash } from 'node:crypto'
import { mkdir, writeFile } from 'node:fs/promises'
import { cpus, loadavg } from 'node:os'
import { dirname, join } from 'node:path'
import { Schema } from 'effect'
import { isThere, readIfThere } from '../closed/if-there.ts'
import { run } from '../closed/programs.ts'
import { keepsFolder } from '../gate/before.ts'
import { idFrom, type Report } from '../reports/form.ts'
import { damagesIn, type Damage, type Tried } from './damage.ts'
import { measuresIn, Night, worse, type Measure, type Worse } from './measures.ts'
import { seed, seeds, type Needs, type Step } from './steps.data.ts'

export type State = 'passed' | 'FAILED' | 'not decided' | 'not run'
export interface Done {
  readonly step: Step
  readonly state: State
  readonly minutes: number
  readonly why: string
  readonly measures: readonly Measure[]
}
export const isQuiet = (): boolean => (loadavg()[0] ?? 0) <= cpus().length / 2

export async function lacking(repository: string, needs: readonly Needs[]): Promise<readonly Needs[]> {
  const there: Readonly<Record<Needs, () => Promise<boolean> | boolean>> = {
      'the licensed models': () => isThere(join(repository, 'test-files')),
      'the public workbooks': () => isThere(join(repository, 'reference/apache-poi/test-data/spreadsheet')),
      Docker: async () => (await run('docker', ['info'])).code === 0,
      Chrome: () => isThere('/Applications/Google Chrome.app'),
      LibreOffice: () => isThere('/Applications/LibreOffice.app'),
      'a quiet computer': isQuiet,
    },
    missing: Needs[] = []
  for (const need of needs) if (!(await there[need]())) missing.push(need)
  return missing
}
const withoutWords = (step: string, measures: readonly Measure[]): readonly Measure[] =>
  measures.map((m) => ({
    ...m,
    name: `${step}: the measure ${createHash('sha256').update(m.name).digest('hex').slice(0, 8)}, whose words stay in the log`,
  }))
const numberOf = (day: string): number => Number(day.replaceAll('-', '')),
  fillIn = (word: string, day: string): string =>
    word === seeds
      ? [1, 2, 3].map((n) => String(numberOf(day) * 10 + n)).join(',')
      : word === seed
        ? String(numberOf(day))
        : word
export const commandOn = (day: string, { command }: Step): readonly string[] => command.map((word) => fillIn(word, day))
export async function runStep(repository: string, step: Step, folder: string, day: string): Promise<Done> {
  const missing = await lacking(repository, step.needs),
    log = join(folder, `${step.name}.log`)
  if (missing.length > 0)
    return { step, state: 'not run', minutes: 0, measures: [], why: `It needs ${missing.join(' and ')}` }
  const from = Date.now(),
    { code, out, tookTooLong } = await run(process.execPath, commandOn(day, step), {
      in: repository,
      minutes: step.minutes,
    }),
    minutes = Math.round((Date.now() - from) / 6_000) / 10
  await writeFile(log, out)
  const state =
      code === 0
        ? 'passed'
        : code === 2 && (step.measures === true || step.mayNotDecide === true)
          ? 'not decided'
          : 'FAILED',
    last = out.trim().split('\n').slice(-12).join('\n').slice(-1_500)
  return {
    step,
    state,
    minutes,
    measures:
      step.measures !== true
        ? []
        : step.speaksOfModels === true
          ? withoutWords(step.name, measuresIn(step.name, out))
          : measuresIn(step.name, out),
    why:
      state === 'passed'
        ? ''
        : tookTooLong
          ? `It was stopped after ${step.minutes} minutes`
          : step.speaksOfModels === true
            ? `Its words may speak of licensed models, so they stay in ${log}`
            : last,
  }
}

const nights = (repository: string): string => join(keepsFolder(repository), 'nightly/nights.json')
export async function earlierNights(repository: string): Promise<readonly Night[]> {
  const kept = (await readIfThere(nights(repository))) ?? '[]'
  return Schema.decodeUnknownSync(Schema.Array(Night))(JSON.parse(kept))
}
export async function keepNight(
  repository: string,
  earlier: readonly Night[],
  tonight: Night,
): Promise<readonly Worse[]> {
  await mkdir(dirname(nights(repository)), { recursive: true })
  await writeFile(nights(repository), JSON.stringify([...earlier, tonight]))
  return worse(earlier, tonight)
}
const inDamage = /^packages\/(core|ooxml|draw|sheet|deck|doc|server)\/src\/(?!editor\/).*\.ts$/,
  notInDamage = /\.(test|cases|data)\.ts$|\/public(\.docs)?\.ts$/
export async function damagesSince(repository: string, since: string, commit: string): Promise<readonly Damage[]> {
  const changed = (await run('git', ['diff', '--name-only', '--diff-filter=AM', since, commit], { in: repository })).out
      .split('\n')
      .filter((path) => inDamage.test(path) && !notInDamage.test(path)),
    found: Damage[] = []
  for (const path of changed)
    found.push(...(await damagesIn(path, (await run('git', ['show', `${commit}:${path}`], { in: repository })).out)))
  return found
}

const fromRun = (day: string, did: string, expected: string, happened: string): Report => ({
  id: idFrom(day, did),
  sender: 'nightly run',
  did,
  expected,
  happened,
  crashed: false,
  serious: null,
  file: null,
  fromOutside: false,
  lookedAt: true,
})
export function reportsOf(
  day: string,
  done: readonly Done[],
  slower: readonly Worse[],
  unnoticed: readonly Tried[],
): readonly Report[] {
  return [
    ...done
      .filter((d) => d.state === 'FAILED')
      .map(({ step, why }) =>
        fromRun(
          day,
          `Nightly step ${step.name}: bun ${commandOn(day, step).join(' ')}`,
          step.does,
          why === '' ? 'It failed and said nothing' : why,
        ),
      ),
    ...(slower.length === 0
      ? []
      : [
          fromRun(
            day,
            'Nightly measures compared with earlier nights',
            'Nothing gets slower or larger',
            slower
              .slice(0, 20)
              .map((w) => `${w.name}: ${w.was} ${w.unit}, now ${w.now} ${w.unit}, since ${w.since}`)
              .join('\n')
              .slice(0, 3_900),
          ),
        ]),
    ...(unnoticed.length === 0
      ? []
      : [
          fromRun(
            day,
            'Nightly damage done to the code on purpose',
            'A case notices each damage',
            unnoticed
              .map(({ damage: d }) => `${d.file}:${d.line} with ${d.now} in place of ${d.was.slice(0, 80)}`)
              .join('\n')
              .slice(0, 3_900),
          ),
        ]),
  ]
}
export function inShort(
  night: { readonly day: string; readonly commit: string; readonly unsaved: number },
  done: readonly Done[],
  slower: readonly Worse[],
  tried: readonly Tried[],
  reports: readonly string[],
): string {
  const unnoticed = tried.filter((t) => !t.noticed)
  return [
    `# Night of ${night.day}`,
    '',
    `Commit ${night.commit.slice(0, 7)}${night.unsaved === 0 ? '' : `, with ${night.unsaved} files that nobody has committed`}.`,
    '',
    '| Step | Result | Minutes |',
    '| --- | --- | --- |',
    ...done.map((d) => `| ${d.step.name} | ${d.state}${d.state === 'not run' ? `. ${d.why}` : ''} | ${d.minutes} |`),
    '',
    `Damage: ${tried.length} places were damaged, and ${unnoticed.length} of them were not noticed.`,
    ...unnoticed.map(({ damage: d }) => `- ${d.file}:${d.line}, \`${d.was.slice(0, 60)}\` became \`${d.now}\``),
    '',
    slower.length === 0 ? 'Nothing got slower or larger than on earlier nights.' : 'Slower or larger than before:',
    ...slower.map((w) => `- ${w.name}: ${w.was} ${w.unit}, now ${w.now} ${w.unit}, since ${w.since}`),
    '',
    reports.length === 0 ? 'Nothing to repair.' : 'Reports to repair:',
    ...reports.map((path) => `- bun run repair ${path}`),
    '',
  ].join('\n')
}
