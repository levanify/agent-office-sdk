import { readFile, realpath } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { z } from 'zod'
import { ProofHistory } from './history.ts'
import { firstOf } from '../gate/first-failure.ts'
import type { Claim } from './assess.ts'
import { measuredTests } from './measured.ts'
import { NativeMismatch, references } from './native.ts'
import { commandPins, fingerprint } from './catalog.ts'

const words = z.string().trim().min(1)
const commit = z.string().regex(/^[a-f0-9]{40}$/)
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const details = { id: words, build: commit, run: words, fixture: words, expected: words, actual: words }
const location = z.string().regex(/^docs\/coverage\/evidence\/(?:[a-z0-9-]+\/)*[a-z0-9-]+\.(json|txt|csv)$/)
export const evidence = z.discriminatedUnion('kind', [
  z.strictObject({ ...details, kind: z.literal('red'), file: words, title: words }),
  z.strictObject({
    ...details,
    kind: z.enum(['integration', 'native', 'performance']),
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
export const reviewSource = (path: string): boolean =>
  [
    'packages/checks/factory/expanded/catalog.ts',
    'packages/checks/factory/expanded/action-contracts.ts',
    'packages/checks/factory/expanded/history.ts',
    'packages/checks/factory/expanded/v1.ts',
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
    'packages/checks/src/factory/reviewed-modules.test.ts',
    'packages/checks/src/factory/pdf-inventory.test.ts',
    'packages/checks/src/factory/edit-wording.test.ts',
    'packages/checks/src/factory/session-wording.test.ts',
    'packages/checks/src/factory/active-roadmap.test.ts',
    'packages/checks/src/factory/roadmap-binding.test.ts',
    'packages/checks/src/factory/original-review.test.ts',
    'packages/checks/src/factory/review-binding.test.ts',
    'packages/checks/src/factory/onboarding-review.test.ts',
    'packages/checks/src/factory/model-counts.test.ts',
    'packages/checks/src/factory/model-workers.test.ts',
    'packages/checks/src/factory/model-partitions.test.ts',
    'packages/checks/src/factory/model-replies.test.ts',
    'packages/checks/src/factory/child-verification.test.ts',
  ].includes(path)
export const caseFile = /\.(test|cases)\.tsx?$/
export function bindingErrors(claim: Claim, changed: readonly string[], history: readonly Coverage[] = []): string[] {
  const { id, sources, tests, receipts } = claim,
    errors: string[] = []
  const fresh = sources.some(({ path }) => changed.includes(path))
  for (const { path } of sources)
    if (id === 'WORK-G1' ? !reviewSource(path) : !product.test(path) || caseFile.test(path))
      errors.push(id + ' invalid product path ' + path)
  if (fresh && !receipts.some(({ kind }) => kind === 'red')) errors.push(id + ' missing red proof for changed work')
  if (fresh && !tests.some(({ file }) => changed.includes(file))) errors.push(id + ' missing changed test')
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
  const name = join(repository, location.parse(path))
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

const focusFile = 'packages/checks/src/beside-chat/protected-focus.test.ts'
const firstFocus = 'c001acf1a513dbf708185533faf42f5bb0b6ab02'
const focusRepeat = '59b30ed4c21e636b06c8b718523e0c81b9e960c8'
const focusDigests = new Set([
  'f135f112f896b18665749caff1d4d685e76c47dd8e90ad1cbce0ba50fc12720a',
  '00d31fa2984b587e92777b1bebcc8d1b098e63adb6ed49fb53308092385a6c18',
  '038cce473aa52fca65fd84236f567118d567b83e6c68afc9bca574c0e7173ce6',
  '53babbabb640ae2fe756259a536d0beab2381d751713653b9a0fd7f2158badbd',
])
function originalModule(claim: Claim, file: string, build: string, report: string, current: string) {
  if (claim.id === 'SH-70' && file === focusFile && (build === firstFocus || build === focusRepeat)) {
    const reviewed = claim.receipts.filter((r) => r.kind === 'red' && focusDigests.has(r.report.digest))
    if (
      !focusDigests.has(report) ||
      new Set(reviewed.map((r) => r.report.digest)).size !== focusDigests.size ||
      reviewed.length !== focusDigests.size ||
      current !== '766c344fc3697f555eabc4ebdad0b0b6bd9d46fa66e47a8a669f931bf3d4d9f2'
    )
      throw Error('SH-70 requires both first failures and both reviewed repetitions')
    if (build === firstFocus) return { digest: '93ff213c9936c8897565e7c4b5659f48d2d91a4325647abc87d29ea135ee8491' }
    return { digest: current, repeatOf: firstFocus }
  }
  if (
    file === 'packages/pdf/src/file/atomic-edits.test.ts' &&
    build === 'eba0808ab95375c10c1309d0ec74d7b50f85c257' &&
    current === '68e774b753327253419378282056280ee7b9c29ad602fb14cce959c6a3e464d1' &&
    ((claim.id === 'CMD-PDF-SET-BOOKMARKS' &&
      report === '50d9274d2133098cc35252cb5b1ff92e29fccce0028275b50dd95cd9057a7863') ||
      (claim.id === 'CMD-PDF-SET-LINK-TARGET' &&
        report === '289419808c28cde874201c0bee5250bb35751826380066a42c61099a93fc33d7'))
  )
    return { digest: '8ab280a1f2f648770f21c57b0ba115c54a43eea5a6f7098af09ab21b17a1038d' }
  return { digest: current }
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
      result = evidence.parse(JSON.parse(text))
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
        ...originalModule(claim, test.file, result.build, report.digest, test.digest),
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
const retainedFailure = z.strictObject({ id: words, path: location, digest })
export const retainedFailures = z.array(retainedFailure)
export function lostCoverage(
  history: readonly Coverage[],
  claims: readonly Claim[],
  retained: readonly z.infer<typeof retainedFailure>[] = [],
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
