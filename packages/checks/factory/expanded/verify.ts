import { missingRows, sharedTests } from './missing-rows.ts'
import { firstReleaseAt, placeOf, releaseReport, v1At, v1Report } from './v1.ts'
import { globSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { workbooks } from '@office/sheet'
import { successfulRun } from '../runtime/junit.ts'
import { titlesIn } from '../release/all-tests.ts'
import { linesIn } from '../release/plan.ts'
import { unknownNumbers, type Ran } from '../release/standing.ts'
import { assess, record, referencesIn } from './assess.ts'
import { fingerprint, original, scopeAt } from './catalog.ts'
import { editCase, formulaDrift } from './commands.ts'
import { corrections, readCorrections } from './corrected.ts'
import { exemptions, movedAway, readExempt, type Exempt } from './exempt.ts'
import { fixturesOf } from './fixtures.ts'
import { asMeasured, beforeMove, isCaseGone, isGone, isOut, movedOutAt, type MovedOut } from './moved-out.ts'
import { ownership } from './owners.ts'
import {
  bindingErrors,
  compareFiles,
  lostCoverage,
  namesLibraries,
  product,
  reviewSource,
  reviewTest,
  retainedFailures,
  verifyProofs,
} from './proof.ts'

const told = Schema.Struct({
  success: Schema.Literal(true),
  testResults: Schema.Array(
    Schema.Struct({
      name: Schema.String,
      assertionResults: Schema.Array(Schema.Struct({ title: Schema.String, status: Schema.String })),
    }),
  ).check(Schema.isMinLength(1)),
})
export function readRun(repository: string, raw: string): readonly Ran[] {
  if (raw.trimStart().startsWith('<')) return successfulRun(raw).tests
  return Schema.decodeUnknownSync(told)(JSON.parse(raw)).testResults.flatMap(({ name, assertionResults }) =>
    assertionResults.map(({ title, status }): Ran => ({
      file: relative(repository, name),
      title,
      state: status === 'passed' ? 'passed' : status === 'failed' ? 'failed' : 'did not run',
    })),
  )
}
const history = Schema.Array(
  taking({
    id: Schema.String,
    file: Schema.String,
    title: Schema.String,
    covers: Schema.Array(Schema.String).check(Schema.isMinLength(1)),
  }),
)
const hashes = Schema.Record(Schema.String, Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/)))
const exclude = (name: string): boolean => /(^|\/)(node_modules|dist|dist-chat|\.vite)(\/|$)/.test(name)
export const baselineAt = async (repository: string): Promise<ReadonlyMap<string, string>> =>
  new Map(
    Object.entries(Schema.decodeUnknownSync(hashes)(JSON.parse(await original(repository, 'source-baseline.json')))),
  )
export async function snapshot(repository: string) {
  const { moved } = readExempt(await original(repository, 'exempt-from-proof.json'))
  return filesAgainst(repository, await baselineAt(repository), moved, await movedOutAt(repository))
}
export async function filesAgainst(
  repository: string,
  baseline: ReadonlyMap<string, string>,
  moved: Exempt['moved'],
  out?: MovedOut,
) {
  const paths = globSync(
    [
      '{packages,app,plugin,packaging}/**/*.{ts,tsx,mts,cts,js,jsx,mjs,cjs,css,html,sql,json,xml}',
      'packaging/**/{Dockerfile,Dockerfile.*,*.yaml,*.yml,*.sh}',
    ],
    { cwd: repository, exclude },
  )
  const left = paths.filter((path) => out !== undefined && isGone(out, path))
  if (left.length > 0) throw new Error(left.join(', ') + ' moved out and may not come back under the same name')
  const before = new Map(
    [...baseline].filter(([path]) => !namesLibraries(path) && (out === undefined || !isGone(out, path))),
  )
  const files = new Map<string, string>()
  for (const path of new Set([...before.keys(), ...paths])) {
    if (!product.test(path) && !reviewSource(path) && !path.startsWith('packages/checks/src/')) continue
    if (path.endsWith('.d.ts') && !paths.includes(path)) continue
    if (await movedAway(repository, before, moved, path)) continue
    const content = await readFile(join(repository, path), 'utf8')
    files.set(path, fingerprint(content))
  }
  const changed = compareFiles(before, files).filter(
    (path) => !namesLibraries(path) && (reviewTest(path) || !path.startsWith('packages/checks/src/factory/')),
  )
  return { before, files, changed }
}
export async function verifyAt(repository: string, ran?: readonly Ran[]) {
  const read = (file: string): Promise<string> => readFile(join(repository, 'docs', file), 'utf8')
  const [out, specs, titles, snapshotNow, raw, legacy, gaps] = await Promise.all([
    movedOutAt(repository),
    scopeAt(repository),
    titlesIn(repository),
    snapshot(repository),
    read('coverage/claims.json'),
    read('capabilities.md'),
    read('known-gaps.md'),
  ])
  const assigned = ownership(
    await read('coordination/owners.json'),
    linesIn(legacy).map((line) => line.id),
    specs.map((spec) => spec.id),
  )
  const claims = Schema.decodeUnknownSync(Schema.Array(record))(JSON.parse(raw)),
    { files, changed } = snapshotNow
  const bySpec = new Map(specs.map((spec) => [spec.id, spec]))
  const templates = new Map<string, string>(),
    examples: Named[] = []
  for (const { id, tests } of claims) {
    const spec = bySpec.get(id)
    if (spec?.family !== 'Command') continue
    for (const { file, title } of tests) {
      const pattern = editCase(spec, file, title)
      if (pattern === undefined) continue
      const source = templates.get(file) ?? (await readFile(join(repository, file), 'utf8'))
      templates.set(file, source)
      if (source.includes(pattern)) examples.push({ file, title })
    }
  }
  const harness = new Map<string, ReadonlySet<string>>()
  for (const claim of claims)
    for (const { file, fixtures } of claim.tests) {
      if (fixtures !== undefined && files.has(file) && !harness.has(file))
        harness.set(file, await fixturesOf(file, await readFile(join(repository, file), 'utf8')))
    }
  const spared = exemptions(readExempt(await original(repository, 'exempt-from-proof.json')), {
    known: new Set(bySpec.keys()),
    claims,
    files,
    before: snapshotNow.before,
    changed,
  })
  const result = assess({
    specs,
    claims,
    before: snapshotNow.before,
    files,
    changed,
    harness,
    titles: [...titles, ...examples],
    ran,
    exempt: spared.paths,
  })
  const known = new Set([
    ...linesIn(legacy).map(({ id }) => id),
    ...[...gaps.matchAll(/^\| (K\d{2}) \|/gm)].map(([, id = '']) => id),
  ])
  const retained = Schema.decodeUnknownSync(history)(
    JSON.parse(await original(repository, 'case-history.json')),
  ).filter(({ id, file, title }) => !isOut(out, id) && !isCaseGone(out, file, title))
  const before = beforeMove(out)
  const failures = corrections(readCorrections(await original(repository, 'corrected-failures.json')), {
    kept: Schema.decodeUnknownSync(retainedFailures)(
      JSON.parse(await original(repository, 'first-failures.json')),
    ).filter(({ id, path }) => !isOut(out, id) && !out.failures.includes(path)),
    claims,
    files: new Map([...files].map(([path, now]) => [path, before(path, now)])),
  })
  const errors = [
    ...result.errors,
    ...spared.errors,
    ...failures.errors,
    ...lostCoverage(retained, claims, failures.remaining),
    ...unknownNumbers(known, [...titles, ...(ran ?? [])]),
  ]
  errors.push(
    ...formulaDrift(
      workbooks.formulas().map((f) => f.name),
      specs.filter((s) => s.family === 'Formula').map((s) => s.id),
      claims.filter((c) => bySpec.get(c.id)?.family === 'Formula').map((c) => c.id),
    ),
  )
  for (const one of ran ?? [])
    if (!/^[A-Z]\d{2} /.test(one.title)) errors.push(one.file + ' missing capability on ' + one.title)
  const native = Schema.Record(
    Schema.String,
    Schema.Array(Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))).check(Schema.isMinLength(1)),
  )
  const comparisons = Object.fromEntries(
    Object.entries(
      Schema.decodeUnknownSync(native)(JSON.parse(await original(repository, 'native-history.json'))),
    ).filter(([id]) => !isOut(out, id)),
  )
  for (const id of Object.keys(comparisons))
    if (!claims.some((claim) => claim.id === id)) errors.push(id + ' lost native evidence')
  for (const claim of claims) errors.push(...bindingErrors(claim, changed, retained, spared))
  await verifyProofs(repository, asMeasured(out, claims), comparisons)
  const byId = new Map(claims.map((one) => [one.id, one])),
    decided = await firstReleaseAt(repository)
  const ledger = specs.map((spec) => {
    const claim = byId.get(spec.id)
    const phase = result.phases.get(spec.id)
    if (phase === undefined) throw new Error(spec.id + ' missing verification stages')
    return {
      ...spec,
      ...phase,
      firstFailure: spared.firstFailure.has(spec.id) ? 'exempt' : phase.firstFailure,
      place: placeOf(decided, spec),
      ownership: assigned.expanded.get(spec.id),
      missing: result.stages.get(spec.id) ?? ['implementation', ...spec.required],
      sources: claim?.sources ?? [],
      retiredDeclarations: claim?.retiredDeclarations ?? [],
      tests: claim?.tests ?? [],
      receipts: claim?.receipts ?? [],
      release: errors.length > 0 ? 'hold' : phase.release,
    }
  })
  const scope = await v1At(repository)
  const v1 = v1Report(
    scope,
    linesIn(legacy).map((line) => line.id),
    ledger,
  )
  const firstRelease = releaseReport(decided, ledger)
  const unregistered = missingRows(decided, scope.active, {
    rows: ledger,
    shared: await sharedTests(repository),
    titles: [...titles, ...examples],
  })
  errors.push(...v1.errors, ...firstRelease.errors, ...unregistered.errors)
  const checked = errors.length === 0 ? ledger : ledger.map((row) => ({ ...row, release: 'hold' }))
  return {
    errors,
    open: result.open,
    ledger: checked,
    v1,
    withoutRow: unregistered.missing,
    movedOut: { products: out.products, measuredBefore: out.shared.map(({ path }) => path) },
    exempt: { firstFailure: [...spared.firstFailure], sameTests: [...spared.sameTests], paths: [...spared.paths] },
    replaced: failures.replaced,
    firstRelease: {
      ...firstRelease,
      ready: ran !== undefined && errors.length === 0 && firstRelease.blocked.length === 0,
    },
    ready: result.ready && errors.length === 0,
  }
}

type Named = Pick<Ran, 'file' | 'title'>
export function changeErrors(
  known: ReadonlySet<string>,
  before: readonly Named[],
  after: readonly Named[],
): readonly string[] {
  const names = new Set(before.map((one) => JSON.stringify([one.file, one.title])))
  const added = after.filter((one) => !names.has(JSON.stringify([one.file, one.title])))
  if (added.length === 0) return ['Add a new behavioral test with an expanded capability ID']
  return added.flatMap(({ file, title }) => {
    const ids = referencesIn(title)
    if (ids === undefined) return [file + ' malformed capability reference in ' + title]
    if (ids.length === 0) return [file + ' needs [cap:ID] for ' + title]
    return ids.filter((id) => !known.has(id)).map((id) => file + ' unknown capability ' + id)
  })
}
