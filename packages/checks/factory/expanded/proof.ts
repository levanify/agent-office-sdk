import { readFile, realpath } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { Schema } from 'effect'
import { oneBy, taking } from '@office/core'
import { ProofHistory } from './history.ts'
import { firstOf } from '../gate/first-failure.ts'
import type { Claim } from './assess.ts'
import type { Spared } from './exempt.ts'
import { measuredTests } from './measured.ts'
import { NativeMismatch, references } from './native.ts'
import { commandPins, fingerprint } from './catalog.ts'

const words = Schema.Trim.check(Schema.isMinLength(1))
const commit = Schema.String.check(Schema.isPattern(/^[a-f0-9]{40}$/))
const digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const details = { id: words, build: commit, run: words, fixture: words, expected: words, actual: words }
const location = Schema.String.check(
  Schema.isPattern(/^docs\/coverage\/evidence\/(?:[a-z0-9-]+\/)*[a-z0-9-]+\.(json|txt|csv)$/),
)
export const evidence = oneBy('kind', [
  taking({ ...details, kind: Schema.Literal('red'), file: words, title: words }),
  taking({
    ...details,
    kind: Schema.Literals(['integration', 'native', 'performance']),
    client: words,
    scope: words,
    provider: words,
    path: location,
    digest,
  }),
])
export function compareFiles(before: ReadonlyMap<string, string>, after: ReadonlyMap<string, string>): string[] {
  return [...new Set([...before.keys(), ...after.keys()])].filter((path) => before.get(path) !== after.get(path))
}
export const product = /^(?:packages\/(?!checks\/)|app\/|plugin\/|packaging\/)/
export const namesLibraries = (path: string): boolean => /(?:^|\/)(?:package\.json|Dockerfile(?:\.[^/]+)?)$/.test(path)
export const reviewSource = (path: string): boolean =>
  [
    'packages/checks/factory/expanded/catalog.ts',
    'packages/checks/factory/expanded/action-contracts.ts',
    'packages/checks/factory/expanded/exempt.ts',
    'packages/checks/factory/expanded/corrected.ts',
    'packages/checks/factory/expanded/missing-rows.ts',
    'packages/checks/factory/expanded/fixtures.ts',
    'packages/checks/factory/expanded/history.ts',
    'packages/checks/factory/expanded/v1.ts',
    'packages/checks/factory/expanded/moved-out.ts',
    'packages/checks/factory/expanded/protected.ts',
    'packages/checks/factory/release.ts',
    'packages/checks/factory/reports/catalogue-browser.ts',
    'packages/checks/factory/reports/feature-catalogue.ts',
    'packages/checks/factory/release/original-review.ts',
    'packages/checks/factory/release/target-examples.data.ts',
    'packages/checks/factory/release/model-counts.ts',
    'packages/checks/factory/model-check.ts',
    'packages/checks/factory/model-worker.ts',
    'packages/checks/factory/release/model-trials.ts',
    'packages/checks/factory/expanded/proof.ts',
    'packages/checks/factory/expanded/assess.ts',
    'packages/checks/factory/expanded/verify.ts',
  ].includes(path)
export const reviewTest = (path: string): boolean =>
  [
    'packages/checks/src/factory/artifact-contracts.test.ts',
    'packages/checks/src/factory/command-history.test.ts',
    'packages/checks/src/factory/permission-history.test.ts',
    'packages/checks/src/factory/edit-wording.test.ts',
    'packages/checks/src/factory/session-wording.test.ts',
    'packages/checks/src/factory/active-roadmap.test.ts',
    'packages/checks/src/factory/first-release.test.ts',
    'packages/checks/src/factory/exempt-proof.test.ts',
    'packages/checks/src/factory/corrected-failures.test.ts',
    'packages/checks/src/factory/missing-rows.test.ts',
    'packages/checks/src/factory/recorded-moves.test.ts',
    'packages/checks/src/factory/unchanged-rules.test.ts',
    'packages/checks/src/factory/roadmap-binding.test.ts',
    'packages/checks/src/factory/original-review.test.ts',
    'packages/checks/src/factory/review-binding.test.ts',
    'packages/checks/src/factory/model-counts.test.ts',
    'packages/checks/src/factory/model-workers.test.ts',
    'packages/checks/src/factory/model-partitions.test.ts',
    'packages/checks/src/factory/model-replies.test.ts',
    'packages/checks/src/factory/child-verification.test.ts',
    'packages/checks/src/factory/copied-formula.test.ts',
    'packages/checks/src/factory/download-wording.test.ts',
    'packages/checks/src/factory/linked-reviews.test.ts',
    'packages/checks/src/factory/selection-order.test.ts',
    'packages/checks/src/factory/moved-out.test.ts',
  ].includes(path)
export const caseFile = /\.(test|cases)\.tsx?$/
export function bindingErrors(
  claim: Claim,
  changed: readonly string[],
  history: readonly Coverage[] = [],
  spared?: Spared,
): string[] {
  const { id, sources, tests, receipts } = claim,
    errors: string[] = []
  const fresh = sources.some(({ path }) => changed.includes(path))
  for (const { path } of sources)
    if (id === 'WORK-G1' ? !reviewSource(path) : !product.test(path) || caseFile.test(path))
      errors.push(id + ' invalid product path ' + path)
  if (fresh && spared?.firstFailure.has(id) !== true && !receipts.some(({ kind }) => kind === 'red'))
    errors.push(id + ' missing red proof for changed work')
  if (fresh && spared?.sameTests.has(id) !== true && !tests.some(({ file }) => changed.includes(file)))
    errors.push(id + ' missing changed test')
  for (const { file, title, covers } of tests) {
    if (!caseFile.test(file)) errors.push(id + ' invalid test file ' + file)
    const existing = history.some((one) => one.id === id && one.file === file && one.title === title)
    if (changed.includes(file) && !existing && !title.includes('[cap:' + id + ']'))
      errors.push(file + ' needs [cap:' + id + ']')
    if (covers.includes('sdk') && (covers.includes('http') || covers.includes('mcp')))
      errors.push(file + ' needs a separate installed sdk case')
    if (covers.includes('native') && !file.startsWith('packages/checks/'))
      errors.push(file + ' native cases require the interoperability harness')
  }
  return errors
}
async function artifact(repository: string, path: string, hash: string): Promise<string> {
  const name = join(repository, Schema.decodeUnknownSync(location)(path))
  if (relative(await realpath(repository), await realpath(name)) !== path)
    throw new Error(path + ' is not a local evidence file')
  const content = await readFile(name, 'utf8')
  if (fingerprint(content) !== hash || content.trim() === '') throw new Error(path + ' empty or stale evidence')
  return content
}
export async function verifyProof(repository: string, claim: Claim, retained: readonly string[] = []): Promise<void> {
  await verifyProofs(repository, [claim], { [claim.id]: retained })
}

export async function verifyProofs(
  repository: string,
  claims: readonly Claim[],
  comparisons: Readonly<Record<string, readonly string[]>>,
): Promise<void> {
  const history = new ProofHistory(commandPins)
  for (const claim of claims) await collect(repository, claim, comparisons[claim.id] ?? [], history)
  await history.verify(repository, (path) => (product.test(path) || reviewSource(path)) && !caseFile.test(path))
}

async function collect(
  repository: string,
  claim: Claim,
  retained: readonly string[],
  history: ProofHistory,
): Promise<void> {
  const observed = new Set<string>()
  for (const { kind, report } of claim.receipts) {
    const text = await artifact(repository, report.path, report.digest),
      result = Schema.decodeUnknownSync(evidence)(JSON.parse(text))
    if (result.id !== claim.id || result.kind !== kind) throw new Error(report.path + ' wrong capability or stage')
    history.build(result.build)
    if (result.kind === 'red') {
      const test = claim.tests.find(({ file, title }) => file === result.file && title === result.title)
      const failure = firstOf({ state: 'failed', says: result.actual })
      if (test === undefined || failure.first !== 'fails as it should' || !result.actual.includes(result.expected))
        throw new Error(report.path + ' missing expected assertion failure')
      history.red(result.build, {
        id: claim.id,
        file: test.file,
        title: test.title,
        digest: test.digest,
        paths: claim.sources.map((source) => source.path),
        report: report.path,
      })
    } else {
      if (result.actual !== result.expected || result.path === report.path)
        throw new Error(report.path + ' unsuccessful comparison')
      const body = await artifact(repository, result.path, result.digest)
      if (kind === 'native') {
        for (const reference of references(result, body)) observed.add(reference)
      } else {
        for (const [file, hash] of measuredTests(result, body, claim.tests)) {
          history.snapshot({ build: result.build, path: file, digest: hash, measured: true })
        }
      }
      for (const source of claim.sources)
        history.snapshot({ build: result.build, path: source.path, digest: source.digest, measured: false })
    }
  }
  if (retained.some((reference) => !observed.has(reference)))
    throw new NativeMismatch('lost', claim.id + ' lost native comparison')
}

interface Coverage {
  readonly id: string
  readonly file: string
  readonly title: string
  readonly covers: readonly string[]
}
const retainedFailure = taking({ id: words, path: location, digest })
export const retainedFailures = Schema.Array(retainedFailure)
export function lostCoverage(
  history: readonly Coverage[],
  claims: readonly Claim[],
  retained: readonly (typeof retainedFailure.Type)[] = [],
): readonly string[] {
  const byId = new Map(claims.map((one) => [one.id, one]))
  const errors = retained.flatMap(({ id, path, digest: hash }) => {
    const kept = byId
      .get(id)
      ?.receipts.some(({ kind, report }) => kind === 'red' && report.path === path && report.digest === hash)
    return kept === true ? [] : [id + ' restore prior red evidence ' + path]
  })
  return errors.concat(
    history.flatMap(({ id, file, title, covers }) => {
      const current = byId.get(id)?.tests.find((one) => one.file === file && one.title === title)
      const retained = new Set<string>(current?.covers)
      return covers
        .filter((name) => !retained.has(name))
        .map((name) => id + ' lost ' + name + ' in ' + file + ' ' + title)
    }),
  )
}
