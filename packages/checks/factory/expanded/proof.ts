import { readFile, realpath } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { z } from 'zod'
import { must, run } from '../closed/programs.ts'
import { firstOf } from '../gate/first-failure.ts'
import type { Claim } from './assess.ts'
import { measuredTests, MeasurementError } from './measured.ts'
import { NativeMismatch, references } from './native.ts'
import { fingerprint } from './catalog.ts'

const words = z.string().trim().min(1)
const commit = z.string().regex(/^[a-f0-9]{40}$/)
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const details = { id: words, build: commit, run: words, fixture: words, expected: words, actual: words }
const location = z.string().regex(/^docs\/coverage\/evidence\/(?:[a-z0-9-]+\/)*[a-z0-9-]+\.(json|txt|csv)$/)
export const evidence = z.discriminatedUnion('kind', [
  z.strictObject({ ...details, kind: z.literal('red'), file: words, title: words }),
  z.strictObject({ ...details, kind: z.enum(['integration', 'native', 'performance']), client: words, scope: words, provider: words, path: location, digest }),
])
export function compareFiles(before: ReadonlyMap<string, string>, after: ReadonlyMap<string, string>): string[] {
  return [...new Set([...before.keys(), ...after.keys()])].filter((path) => before.get(path) !== after.get(path))
}
export const product = /^(?:packages\/(?!checks\/)|app\/|plugin\/|packaging\/)/
export const caseFile = /\.(test|cases)\.tsx?$/
export function bindingErrors(claim: Claim, changed: readonly string[], history: readonly Coverage[] = []): string[] {
  const { id, sources, tests, receipts } = claim, errors: string[] = []
  const fresh = sources.some(({ path }) => changed.includes(path))
  for (const { path } of sources) if (!product.test(path) || caseFile.test(path)) errors.push(id + ' invalid product path ' + path)
  if (fresh && !receipts.some(({ kind }) => kind === 'red')) errors.push(id + ' missing red proof for changed work')
  if (fresh && !tests.some(({ file }) => changed.includes(file))) errors.push(id + ' missing changed test')
  for (const { file, title, covers } of tests) {
    if (!caseFile.test(file)) errors.push(id + ' invalid test file ' + file)
    const existing = history.some((one) => one.id === id && one.file === file && one.title === title)
    if (changed.includes(file) && !existing && !title.includes('[cap:' + id + ']')) errors.push(file + ' needs [cap:' + id + ']')
    if (covers.includes('sdk') && (covers.includes('http') || covers.includes('mcp'))) errors.push(file + ' needs a separate installed sdk case')
    if (covers.includes('native') && !file.startsWith('packages/checks/')) errors.push(file + ' native cases require the interoperability harness')
  }
  return errors
}
async function artifact(repository: string, path: string, hash: string): Promise<string> {
  const name = join(repository, location.parse(path))
  if (relative(await realpath(repository), await realpath(name)) !== path) throw new Error(path + ' is not a local evidence file')
  const content = await readFile(name, 'utf8')
  if (fingerprint(content) !== hash || content.trim() === '') throw new Error(path + ' empty or stale evidence')
  return content
}
export async function verifyProof(repository: string, claim: Claim, retained: readonly string[] = []): Promise<void> {
  const observed = new Set<string>()
  for (const { kind, report } of claim.receipts) {
    const text = await artifact(repository, report.path, report.digest), result = evidence.parse(JSON.parse(text))
    if (result.id !== claim.id || result.kind !== kind) throw new Error(report.path + ' wrong capability or stage')
    const git = (...args: string[]): Promise<string> => must('git', args, { in: repository })
    await git('merge-base', '--is-ancestor', result.build, 'HEAD')
    const atBuild = (path: string): Promise<string> => git('show', result.build + ':' + path)
    if (result.kind === 'red') {
      const test = claim.tests.find(({ file, title }) => file === result.file && title === result.title)
      const failure = firstOf({ state: 'failed', says: result.actual })
      if (test === undefined || failure.first !== 'fails as it should' || !result.actual.includes(result.expected)) throw new Error(report.path + ' missing expected assertion failure')
      if (fingerprint(await atBuild(test.file)) !== test.digest) throw new Error(test.file + ' changed after the failure')
      const parent = result.build + '^'
      const oldTest = await run('git', ['show', parent + ':' + test.file], { in: repository })
      if (oldTest.out.includes(test.title)) throw new Error(report.path + ' test already present before red commit')
      const specs = await git('show', parent + ':docs/coverage/specifications.json')
      if (!specs.includes(JSON.stringify(claim.id))) throw new Error(claim.id + ' specification missing before red commit')
      const changed = (await git('diff', '--name-only', parent, result.build)).trim().split('\n')
      if (changed.some((path) => product.test(path) && !caseFile.test(path))) throw new Error(report.path + ' red commit includes implementation')
      const after = (await git('diff', '--name-only', result.build, 'HEAD')).split('\n')
      if (!claim.sources.some(({ path }) => after.includes(path))) throw new Error(report.path + ' missing subsequent implementation')
    } else {
      if (result.actual !== result.expected || result.path === report.path) throw new Error(report.path + ' unsuccessful comparison')
      const body = await artifact(repository, result.path, result.digest)
      if (kind === 'native') {
        for (const reference of references(result, body)) observed.add(reference)
      } else {
        for (const [file, hash] of measuredTests(result, body, claim.tests)) {
          if (fingerprint(await atBuild(file)) !== hash) throw new MeasurementError('revision', file + ' changed after measured run')
        }
      }
      for (const source of claim.sources) if (fingerprint(await atBuild(source.path)) !== source.digest) throw new Error(source.path + ' changed after evidence build')
    }
  }
  if (retained.some((reference) => !observed.has(reference))) throw new NativeMismatch('lost', claim.id + ' lost native comparison')
}

interface Coverage { readonly id: string; readonly file: string; readonly title: string; readonly covers: readonly string[] }
export function lostCoverage(history: readonly Coverage[], claims: readonly Claim[]): readonly string[] {
  const byId = new Map(claims.map((one) => [one.id, one.tests]))
  return history.flatMap(({ id, file, title, covers }) => {
    const current = byId.get(id)?.find((one) => one.file === file && one.title === title)
    const retained = new Set<string>(current?.covers)
    return covers.filter((name) => !retained.has(name)).map((name) => id + ' lost ' + name + ' in ' + file + ' ' + title)
  })
}
