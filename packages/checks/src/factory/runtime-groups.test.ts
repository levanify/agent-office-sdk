import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { argumentsFor, longestFirst, sharesModules, spread } from '../../factory/runtime/execute.ts'
import { InvalidRun, successfulRun } from '../../factory/runtime/junit.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

it('M07 begins with the group that takes longest, so that it does not end alone after all others', () => {
  const groups = [{ files: ['a', 'b'] }, { files: ['c'] }, { files: ['d', 'slow'] }]
  expect(longestFirst(groups, { slow: 250, c: 40 }).map(({ files }) => files[0])).toEqual(['d', 'c', 'a'])
  expect(longestFirst(groups, {})).toEqual([groups[0], groups[2], groups[1]])
})
it('M07 spreads slow files over the groups of a kind, and gives no group more files than it may have', () => {
  const files = ['a', 'b', 'c', 'd', 'e', 'f'],
    groups = spread(files, 3, { a: 60, b: 50, c: 5 })
  expect(groups.flat().sort()).toEqual(files)
  expect(groups.map((group) => group.length)).toEqual([3, 3])
  expect(groups.map((group) => group.filter((file) => file === 'a' || file === 'b').length)).toEqual([1, 1])
  expect(spread(files, 2, { a: 60 }).map((group) => group.length)).toEqual([2, 2, 2])
  expect(spread(['a', 'b', 'c'], 1, {})).toEqual([['a'], ['b'], ['c']])
})
it('M07 recycles the Bun test process and retains every repeated case in one report', async () => {
  const repo = await SmallRepository.make()
  const files = Array.from(
    { length: 33 },
    (_, index) => 'packages/doc/src/model/document-' + index.toString().padStart(2, '0') + '.test.ts',
  )
  const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts'),
    report = join(repo.folder, 'all.xml')
  const start = () =>
    run(process.execPath, ['--no-env-file', '--no-install', runner, '--workers=1', '--report=' + report, ...files], {
      in: repo.folder,
    })
  const cases = (right: boolean) =>
    "import { appendFileSync } from 'node:fs'\nimport { describe, it, expect } from 'vitest'\nappendFileSync('processes', process.pid + '\\n')\ndescribe('document', () => { for (let n = 0; n < 2; n++) it('M07 checks a value', () => expect(" +
    String(right) +
    ').toBe(true)) })\n'
  try {
    await repo.put(Object.fromEntries(files.map((file) => [file, cases(true)])))
    const first = await start()
    expect(first.code).toBe(0)
    const result = successfulRun(await readFile(report, 'utf8'))
    expect(result.details).toHaveLength(66)
    for (const file of files)
      expect(result.inventory[file]).toEqual([
        ['document', 'M07 checks a value'],
        ['document', 'M07 checks a value'],
      ])
    const pids = (await readFile(join(repo.folder, 'processes'), 'utf8')).trim().split('\n')
    expect(pids).toHaveLength(files.length)
    expect(new Set(pids).size).toBeGreaterThan(1)
    for (const pid of new Set(pids)) expect(pids.filter((id) => id === pid).length).toBeLessThanOrEqual(32)
    await repo.put({ 'packages/doc/src/model/document-00.test.ts': cases(false) })
    expect((await start()).code).not.toBe(0)
    await expect(readFile(report)).rejects.toMatchObject({ code: 'ENOENT' })
  } finally {
    await repo.remove()
  }
}, 60_000)

it('M07 gives each high-memory suite a fresh process and releases it before the next suite', async () => {
  const repo = await SmallRepository.make()
  const files = ['heavy-work', 'hostile-files', 'slow-patterns'].map(
    (name) => 'packages/checks/src/access/' + name + '.test.ts',
  )
  const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts'),
    report = join(repo.folder, 'memory.xml')
  const source =
    "import { appendFileSync } from 'node:fs'\nimport { it, expect } from 'vitest'\nappendFileSync('workers', process.pid + '\\n')\nit('M07 sees its process', () => expect(process.pid).toBeGreaterThan(0))\n"
  try {
    await repo.put(Object.fromEntries(files.map((file) => [file, source])))
    const result = await run(
      process.execPath,
      ['--no-env-file', '--no-install', runner, '--workers=1', '--report=' + report, ...files],
      { in: repo.folder },
    )
    expect(result.code).toBe(0)
    expect(successfulRun(await readFile(report, 'utf8')).details.map(({ file }) => file)).toEqual(files)
    const pids = (await readFile(join(repo.folder, 'workers'), 'utf8')).trim().split('\n')
    expect(pids).toHaveLength(3)
    expect(new Set(pids).size).toBe(3)
  } finally {
    await repo.remove()
  }
}, 60_000)

it('M07 validates the requested worker budget before capping it at the number of test files', () => {
  const files = ['packages/checks/src/access/slow-patterns.test.ts']
  expect(argumentsFor(files, 6, 'one.xml')).toContain('--parallel=1')
  expect(() => argumentsFor(files, 7, 'one.xml')).toThrow(InvalidRun)
})

it('M07 shares loaded modules only between engine tests that leave nothing behind', () => {
  const engine = 'packages/sheet/src/calculator/sums.test.ts',
    plain = "import { sum } from './sum.ts'"
  expect(sharesModules(engine, plain)).toBe(true)
  for (const left of [
    "process.env['ZONE'] = 'UTC'",
    'globalThis.fetch = other',
    'vi.useFakeTimers()',
    'spyOn(Date, "now")',
  ])
    expect(sharesModules(engine, plain + '\n' + left)).toBe(false)
  for (const other of [
    'packages/checks/src/server/doors.test.ts',
    'packages/checks/src/beside-chat/panel.test.ts',
    'packages/react/src/connection/file.test.ts',
    'packages/doc/src/model/one.cases.ts',
    'packages/sheet/src/changing/large-model-repairs.test.ts',
  ])
    expect(sharesModules(other, plain)).toBe(false)
  expect(argumentsFor([engine], 1, 'one.xml')).toContain('--isolate')
  expect(argumentsFor([engine], 1, 'one.xml', true)).toContain('--no-isolate')
})
