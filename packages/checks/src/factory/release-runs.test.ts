import { expect, it } from 'vitest'
import { codeNow, ranOn, runAll } from '../../factory/release/all-tests.ts'
import { SmallRepository } from './small-repository.ts'

const tests = [{ file: 'packages/sheet/src/model/average.test.ts', title: 'N05 works out an average', state: 'passed' }]
const expected = { 'packages/sheet/src/model/average.test.ts': [['N05 works out an average']] }
it('M04 rejects a release report copied from a different commit', async () => {
  const repo = await SmallRepository.make()
  try {
    const code = await codeNow(repo.folder)
    await repo.put({ ['.local/factory/release/' + code.commit + '.json']: JSON.stringify({ commit: 'a'.repeat(40), tests }) })
    expect(await ranOn(repo.folder, code, expected)).toBeUndefined()
  } finally {
    await repo.remove()
  }
})

it('M04 a failing teardown invalidates a previous release run even when every assertion passed', async () => {
  const repo = await SmallRepository.make()
  try {
    await repo.commit({ 'packages/sheet/src/model/teardown.test.ts': "import { afterAll, expect, it } from 'vitest'\nit('N05 passes', () => { expect(2).toBe(2) })\nafterAll(() => { throw new Error('teardown failed') })\n" }, 'exercise teardown')
    const code = await codeNow(repo.folder)
    await repo.put({ ['.local/factory/release/' + code.commit + '.json']: JSON.stringify({ commit: code.commit, tests }) })
    expect(await ranOn(repo.folder, code, expected)).toEqual(tests)
    const result = await runAll(repo.folder, 1, expected)
    expect({ result, evidence: await ranOn(repo.folder, code, expected) }).toEqual({ result: 'no result', evidence: undefined })
  } finally {
    await repo.remove()
  }
})

it('M04 keeps a clean run and reports a later assertion failure against its own revision', async () => {
  const repo = await SmallRepository.make()
  try {
    const first = await codeNow(repo.folder)
    expect(await runAll(repo.folder, 1, expected)).toBe('done')
    expect(await ranOn(repo.folder, first, expected)).toEqual(expect.arrayContaining(tests))
    await repo.commit({ 'packages/sheet/src/model/average.ts': 'export const average = () => 0\n' }, 'break the average')
    const later = await codeNow(repo.folder)
    expect(await ranOn(repo.folder, later, expected)).toBeUndefined()
    expect(await runAll(repo.folder, 1, expected)).toBe('done')
    expect(await ranOn(repo.folder, later, expected)).toContainEqual({ ...tests[0], state: 'failed' })
    expect(await ranOn(repo.folder, { ...later, isClean: false }, expected)).toBeUndefined()
  } finally {
    await repo.remove()
  }
})

it('M04 rejects an incomplete release receipt even on the same commit and with the same case count', async () => {
  const repo = await SmallRepository.make()
  try {
    const code = await codeNow(repo.folder)
    const missing = { 'packages/sheet/src/model/average.test.ts': [['another suite', 'N05 works out an average']] }
    await repo.put({ ['.local/factory/release/' + code.commit + '.json']: JSON.stringify({ commit: code.commit, tests }) })
    expect(await ranOn(repo.folder, code, missing)).toBeUndefined()
    expect(await runAll(repo.folder, 1, missing)).toBe('no result')
    expect(await ranOn(repo.folder, code, expected)).toBeUndefined()
  } finally {
    await repo.remove()
  }
})
