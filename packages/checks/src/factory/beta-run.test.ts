import { mkdir, mkdtemp, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, expect, it } from 'vitest'
import { codeNow } from '../../factory/release/all-tests.ts'
import { joinRuns, runBehind } from '../../factory/release/beta-run.ts'
import { SmallRepository } from './small-repository.ts'

const cells = 'packages/sheet/src/model/average.test.ts',
  largest = 'packages/sheet/src/model/largest.test.ts',
  title = 'N05 works out an average'
const report = (file: string, name = title, count = 1, inside = ''): string =>
  `<testsuites tests="${count}" failures="${inside === '' ? 0 : 1}" skipped="0" errors="0"><testsuite name="${file}" file="${file}" tests="${count}" failures="${inside === '' ? 0 : 1}" skipped="0"><testcase name="${name}" file="${file}">${inside}</testcase></testsuite></testsuites>`
let repo: SmallRepository, parts: string
beforeEach(async () => {
  repo = await SmallRepository.make()
  await repo.commit({ '.gitignore': '.local\n' }, 'ignore results')
  parts = await realpath(await mkdtemp(join(tmpdir(), 'parts-')))
})
afterEach(async () => {
  await repo.remove()
  await rm(parts, { recursive: true, force: true })
})
const part = (commit: string, name: string, xml: string) => writeFile(join(parts, `${commit}-${name}.xml`), xml)

it('M04 joins the parts of one full run and keeps each result', async () => {
  const code = await codeNow(repo.folder)
  await part(code.commit, 'a', report(cells))
  await part(
    code.commit,
    'b',
    report(largest, 'N05 finds', 1, '<failure type="AssertionError">AssertionError: no</failure>'),
  )
  expect(await joinRuns(repo.folder, parts, 'release')).toBe(code.commit)
  expect(await runBehind(repo.folder, code, 'release')).toEqual({
    commit: code.commit,
    tests: [
      { file: cells, title, state: 'passed' },
      { file: largest, title: 'N05 finds', state: 'failed' },
    ],
  })
  expect(await runBehind(repo.folder, code, 'speed')).toBeUndefined()
})

it('M04 refuses parts of two commits, a file that ran twice, an incomplete part and a nameless part', async () => {
  const { commit } = await codeNow(repo.folder)
  const refused = async (name: string, xml: string, expected: object, of = commit) => {
    await rm(parts, { recursive: true, force: true })
    await mkdir(parts)
    await part(commit, 'a', report(cells))
    await part(of, name, xml)
    await expect(joinRuns(repo.folder, parts, 'release')).rejects.toMatchObject(expected)
  }
  const incomplete: unknown = expect.stringContaining('Incomplete')
  await refused('b', report(largest), { cause: 'two commits' }, '0'.repeat(40))
  await refused('b', report(cells), { cause: 'ran twice' })
  await refused('b', report(largest, title, 2), { message: incomplete })
  await writeFile(join(parts, 'later.xml'), report(largest))
  await rm(join(parts, `${commit}-b.xml`))
  await expect(joinRuns(repo.folder, parts, 'release')).rejects.toMatchObject({ cause: 'nameless part' })
})

it('M04 uses an earlier run only while nothing but claims and evidence changed since', async () => {
  const { commit } = await codeNow(repo.folder)
  await part(commit, 'a', report(cells))
  await joinRuns(repo.folder, parts, 'release')
  await repo.commit({ 'docs/coverage/claims.json': '[]\n', 'docs/coverage/evidence/a.json': '{}\n' }, 'evidence')
  const later = await codeNow(repo.folder)
  expect(later.commit).not.toBe(commit)
  expect((await runBehind(repo.folder, later, 'release'))?.commit).toBe(commit)
  expect(await runBehind(repo.folder, { ...later, isClean: false }, 'release')).toBeUndefined()
  await repo.commit({ 'docs/coverage/beta-proof.json': '{}\n' }, 'a new decision')
  expect(await runBehind(repo.folder, await codeNow(repo.folder), 'release')).toBeUndefined()
  await repo.commit({ 'docs/coverage/beta-proof.json': undefined, 'packages/a.ts': 'export {}\n' }, 'code')
  expect(await runBehind(repo.folder, await codeNow(repo.folder), 'release')).toBeUndefined()
})
