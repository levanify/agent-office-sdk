import { Result } from 'effect'
import { issuesIn, readAs } from '@office/core'
import { copyFile, mkdir, readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { freshCopy, removeCopy, type Place } from '../closed/fresh-copy.ts'
import { isThere } from '../closed/if-there.ts'
import { scopeAt } from '../expanded/catalog.ts'
import { changeErrors } from '../expanded/verify.ts'
import { titlesIn } from '../release/all-tests.ts'
import { ownDatabase } from '../closed/own-database.ts'
import { must } from '../closed/programs.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { Entry, isKnownKind, owes } from '../mistakes/entry.ts'
import { readRecord } from '../mistakes/record.ts'
import { crashed, type Report } from '../reports/form.ts'
import { resultsBefore, type Before } from './before.ts'
import { judgePaths, needsChrome } from './by-path.ts'
import { changedCases } from './cases.ts'
import { readChange, type Change, type ChangedFile } from './change.ts'
import { lintProblems, newProblems, typeProblems, type Problem } from './code-problems.ts'
import { answerFrom, askPerson, named, note, refuse, type Finding, type Verdict } from './findings.ts'
import { judgePrevention } from './prevention.ts'
import { judgeProof } from './proof.ts'
import { entriesFolder, judgedByItsCases, mayBeAdded } from './protected.data.ts'
import { judgeWhatBroke, neverPassed } from './nothing-broke.ts'
import { runTests } from './test-results.ts'
import { judgeWithModels } from './with-models.ts'

export interface Asked {
  readonly repository: string
  readonly base: string
  readonly change: string
  readonly report?: Report
  readonly rule?: string
  readonly models?: string
  readonly whole?: boolean
  readonly database?: boolean
  readonly workers?: number
  readonly before?: Before
  readonly tell?: (line: string) => void
}

const isCase = ({ path }: ChangedFile): boolean => judgedByItsCases.test(path),
  isSource = (file: ChangedFile): boolean => !isCase(file) && !file.path.startsWith('packages/checks/')
const apply = (place: Place, patch: string): Promise<string> =>
  must('git', ['apply', '--whitespace=nowarn', '-'], { in: place.folder, says: patch })
const sorry = (what: string, problems: readonly Problem[]): readonly Finding[] =>
  problems.length === 0
    ? []
    : [
        refuse(
          `${problems.length} new problems from ${what}:${named(problems.map((p) => `${p.file}: ${p.says}`.slice(0, 300)))}`,
        ),
      ]

async function oldCasesKept(base: Place, changed: Place, files: readonly ChangedFile[]): Promise<readonly Finding[]> {
  const findings: Finding[] = []
  for (const { path, how } of files.filter(isCase)) {
    const problems =
      how === 'removed'
        ? ['the file is gone']
        : how === 'added'
          ? []
          : await changedCases(
              path,
              await readFile(join(base.folder, path), 'utf8'),
              await readFile(join(changed.folder, path), 'utf8'),
            )
    findings.push(
      ...problems.map((problem) =>
        askPerson(`${path} changes a case that was there, and does not only add one: ${problem}`),
      ),
    )
  }
  return findings
}
async function entryOf(changed: Place, files: readonly ChangedFile[]): Promise<Entry | string> {
  const added = files.filter((f) => f.path.startsWith(entriesFolder)),
    [only] = added
  if (only === undefined || added.length > 1)
    return `A fix brings exactly one new file in ${entriesFolder}. This one brings ${added.length}`
  const read = readAs(Entry, JSON.parse(await readFile(join(changed.folder, only.path), 'utf8')))
  return Result.isSuccess(read)
    ? read.success
    : `${only.path} is not a full entry: ${issuesIn(read.failure)
        .map((issue) => `${issue.path.join('.')}: ${issue.message}`)
        .join('; ')}`
}
async function lendCases(from: Place, to: Place, files: readonly ChangedFile[]): Promise<void> {
  for (const { path, how } of files)
    if (
      how !== 'removed' &&
      (isCase({ path, how, plain: true }) || (how === 'added' && mayBeAdded.some((p) => p.test(path))))
    ) {
      await mkdir(dirname(join(to.folder, path)), { recursive: true })
      await copyFile(join(from.folder, path), join(to.folder, path))
    }
}

async function judgeRunning(
  asked: Asked,
  { patch, files }: Change,
  places: { readonly base: Place; readonly changed: Place; readonly lent: Place },
  allowed: Allowed,
): Promise<readonly Finding[]> {
  const { repository, report, rule, whole = true, workers = 3, models, tell = () => undefined } = asked,
    { base, changed, lent } = places,
    findings: Finding[] = []
  const commit = (await must('git', ['rev-parse', `${asked.base}^{commit}`], { in: repository })).trim(),
    so = (said: readonly Finding[]): boolean => {
      findings.push(...said)
      return findings.some((f) => f.weight === 'refuse')
    }
  await apply(changed, patch)
  if (so(await oldCasesKept(base, changed, files))) return findings
  if (await isThere(join(base.folder, 'docs/coverage/specifications.json'))) {
    const ids = new Set((await scopeAt(base.folder)).map((spec) => spec.id))
    if (so(changeErrors(ids, await titlesIn(base.folder), await titlesIn(changed.folder)).map(refuse))) return findings
  }
  const entry = await entryOf(changed, files)
  if (typeof entry === 'string') return [...findings, refuse(entry)]
  if (!isKnownKind(entry.kind))
    findings.push(
      askPerson(
        `"${entry.kind}" is a new kind of mistake. A person adds it to mistakes/kinds.data.ts, so that nobody can dodge "the second of its kind" with a new word`,
      ),
    )
  const cases = files.filter((f) => isCase(f) && f.how !== 'removed').map((f) => f.path)
  if (cases.length === 0) return [...findings, refuse('The change brings no case. No failing case, no fix')]
  if (!files.some(isSource)) return [...findings, refuse('The change brings a case and repairs nothing')]
  tell('the new cases, without the fix and with it')
  const known = new Set(
    (
      await runTests(base, {
        files: cases.filter((path) => files.some((f) => f.path === path && f.how === 'changed')),
        workers,
        allowed,
      })
    ).keys(),
  )
  await lendCases(changed, lent, files)
  if (
    so(
      judgeProof({
        entry,
        reportSaysCrash: report === undefined || crashed(report),
        known,
        base: await runTests(lent, { files: cases, workers, allowed }),
        changed: await runTests(changed, { files: cases, workers, allowed }),
      }),
    )
  )
    return findings
  tell('everything as it was before')
  const sources = files.filter((f) => f.how !== 'removed' && /\.tsx?$/.test(f.path)),
    related = (place: Place, some: readonly ChangedFile[]): ReturnType<typeof runTests> =>
      runTests(place, { files: some.map((f) => f.path), related: true, workers, allowed })
  const before =
    asked.before ??
    (whole
      ? await resultsBefore({ repository, commit, place: base, workers, allowed })
      : {
          types: await typeProblems(base),
          lint: await lintProblems(base),
          tests: await related(
            base,
            sources.filter((f) => f.how === 'changed'),
          ),
        })
  tell('types and lint')
  const types = newProblems(before.types, await typeProblems(changed)),
    lint = newProblems(before.lint, await lintProblems(changed))
  if (so([...sorry('the types', types), ...sorry('lint', lint)])) return findings
  if (rule !== undefined) {
    const { patch: rulePatch } = await readChange({ repository, base: asked.base, change: rule })
    await apply(changed, rulePatch)
    if (
      so(
        sorry(
          'the new rule. Repair the old places in the first change',
          newProblems(before.lint, await lintProblems(changed)),
        ),
      )
    )
      return findings
  }
  tell('the old mistake, tried again')
  const earlier = (await readRecord(repository)).map((kept) => kept.entry)
  if (
    so(
      await judgePrevention({
        entry,
        owes: owes(entry, report?.serious !== undefined && report.serious !== null, earlier),
        base,
        changed,
        withRule: rule !== undefined,
      }),
    )
  )
    return findings
  tell(whole ? 'every case' : 'the cases that depend on the change')
  const after = whole
      ? await runTests(changed, { files: 'all', leaveOut: neverPassed(before.tests), workers, allowed })
      : await related(changed, sources),
    compared = whole ? before.tests : new Map([...before.tests].filter(([name]) => after.has(name)))
  if (so(await judgeWhatBroke({ base, changed, before: compared, after, allowed }))) return findings
  if (models !== undefined) so(await judgeWithModels(base, changed, models))
  const chrome = needsChrome(files)
  if (chrome.length > 0)
    findings.push(
      askPerson(
        `Only Chrome can show whether ${chrome.join(', ')} is right, and Chrome does not start in a closed place. Read the change, then run bun run test`,
      ),
    )
  return findings
}
async function ruleAlone({ repository, base, rule }: Asked): Promise<readonly Finding[]> {
  if (rule === undefined) return []
  const { files } = await readChange({ repository, base, change: rule }),
    odd = files.filter((f) => !f.path.startsWith('packages/checks/lint/') && f.path !== '.oxlintrc.json')
  return odd.length > 0
    ? [refuse(`The second change holds only the rule. It also changes ${odd.map((f) => f.path).join(', ')}`)]
    : [askPerson('The second change is a lint rule. A person approves it, and then both enter together')]
}
export async function judge(asked: Asked): Promise<Verdict> {
  const change = await readChange(asked)
  if (change.files.length === 0) return { answer: 'nothing changed', findings: [] }
  const paths = judgePaths(change.files),
    first = [...paths.findings, ...(await ruleAlone(asked))]
  if (!paths.mayRun || first.some((f) => f.weight === 'refuse'))
    return answerFrom([...first, note('Nothing was run')], true)
  const copy = (): Promise<Place> => freshCopy({ repository: asked.repository, commit: asked.base }),
    base = await copy(),
    changed = await copy(),
    lent = await copy(),
    database = asked.database === false ? undefined : await ownDatabase()
  try {
    const allowed: Allowed = database === undefined ? {} : { database }
    return answerFrom(
      [
        ...first,
        ...(database === undefined ? [askPerson('There was no database, so the cases of the server did not run')] : []),
        ...(await judgeRunning(asked, change, { base, changed, lent }, allowed)),
      ],
      asked.whole !== false,
    )
  } finally {
    await database?.stop()
    for (const place of [base, changed, lent]) await removeCopy(place)
  }
}
