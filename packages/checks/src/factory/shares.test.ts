import { parse } from 'yaml'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { run } from '../../factory/closed/programs.ts'
import { discover } from '../../factory/runtime/discovery.ts'
import { missingCases, verifiedIn } from '../../factory/runtime/inventory.ts'
import { InvalidRun } from '../../factory/runtime/junit.ts'
import { needsMore, runnable } from '../../factory/runtime/needs-more.ts'
import { changedSince, provenIn, quickOf } from '../../factory/runtime/quick.ts'
import { knownSeconds, putTogether, secondsIn, shareOf, sharesOf } from '../../factory/runtime/shares.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

const report = (file: string, state = ''): string =>
  `<testsuites tests="1" failures="${state === '' ? 0 : 1}" skipped="0"><testsuite name="${file}" file="${file}" tests="1" failures="${state === '' ? 0 : 1}" skipped="0"><testcase name="M07 works" classname="" file="${file}">${state}</testcase></testsuite></testsuites>`
const one = 'packages/doc/src/one.test.ts',
  two = 'packages/doc/src/two.test.ts'

it('M07 gives every test file to exactly one share, and no share much more work than another', () => {
  const files = discover(ourRepository, false),
    seconds = knownSeconds(ourRepository),
    shares = sharesOf(files, seconds, 12),
    totals = shares.map((share) => share.reduce((sum, file) => sum + (seconds[file] ?? 1), 0))
  expect(shares.flat().sort()).toEqual([...files])
  expect(Math.max(...totals) / Math.min(...totals)).toBeLessThan(1.1)
  expect(shareOf(files, seconds, '3/12')).toEqual(shares[2])
  for (const wrong of ['0/12', '13/12', '3', 'a/b']) expect(() => shareOf(files, seconds, wrong)).toThrow(InvalidRun)
})
it('M07 accepts the shares together only when every file and every verified case ran once and passed', () => {
  const both = [report(one), report(two)],
    cases = { [one]: [['M07 works']] }
  expect(putTogether(both, [one, two], cases)).toEqual({ files: 2, cases: 2 })
  expect(() => putTogether([report(one)], [one, two], cases)).toThrow(InvalidRun)
  expect(() => putTogether([...both, report(one)], [one, two], cases)).toThrow(InvalidRun)
  expect(() => putTogether(both, [one, two], { [one]: [['M07 is gone']] })).toThrow(InvalidRun)
  expect(() =>
    putTogether([report(one), report(two, '<failure type="Error" message="no" />')], [one, two], cases),
  ).toThrow(InvalidRun)
})
it('M07 runs every test each night on GitHub without write access, and asks at the end whether every file ran', async () => {
  const workflow = Schema.decodeUnknownSync(
      Schema.Struct({
        on: Schema.Struct({
          schedule: Schema.Array(Schema.Struct({ cron: Schema.String })).check(Schema.isMinLength(1)),
        }),
        permissions: taking({ contents: Schema.Literal('read') }),
        jobs: Schema.Struct({
          share: Schema.Struct({
            strategy: Schema.Struct({ matrix: Schema.Struct({ share: Schema.Array(Schema.Int) }) }),
            steps: Schema.Array(
              Schema.Struct({ uses: Schema.optional(Schema.String), run: Schema.optional(Schema.String) }),
            ),
          }),
          together: Schema.Struct({
            needs: Schema.Literal('share'),
            steps: Schema.Array(Schema.Struct({ run: Schema.optional(Schema.String) })),
          }),
        }),
      }),
    )(parse(await readFile(join(ourRepository, '.github/workflows/nightly.yml'), 'utf8'))),
    { share, together } = workflow.jobs
  expect(share.strategy.matrix.share).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12])
  const commands = share.steps.flatMap((step) => step.run ?? []).join('\n')
  expect(commands).toContain('bun run test --on=github --share=${{ matrix.share }}/12')
  expect(commands).not.toContain('--quick')
  expect(together.steps.flatMap((step) => step.run ?? []).join('\n')).toContain('factory/shares.ts --on=github')
})
it('M07 leaves only long test files for the night, and none that the catalogue names or the change touches', () => {
  const files = ['a', 'b', 'c', 'd'].map((name) => `packages/doc/src/${name}.test.ts`),
    [a = '', b = '', c = '', d = ''] = files
  expect(quickOf(files, { [a]: 60, [b]: 60, [c]: 5 }, new Set([b]))).toEqual([b, c, d])
  const quick = quickOf(discover(ourRepository, false), knownSeconds(ourRepository), provenIn(ourRepository))
  expect(quick).toEqual(expect.arrayContaining([...provenIn(ourRepository)]))
  expect(quick.length).toBeGreaterThan(1500)
})
it('M07 finds the test files that a branch changes, also those not committed yet', async () => {
  const repo = await SmallRepository.make(),
    git = async (...args: readonly string[]) => (await run('git', args, { in: repo.folder })).out.trim()
  try {
    const base = await git('rev-parse', 'HEAD')
    await repo.put({ [one]: 'export {}\n' })
    await git('add', '--all')
    await git('-c', 'user.name=a', '-c', 'user.email=a@b', 'commit', '--quiet', '--message', 'one')
    await repo.put({ [two]: 'export {}\n' })
    const changed = changedSince(repo.folder, base)
    expect([one, two].filter((file) => changed.has(file))).toEqual([one, two])
    expect(changedSince(repo.folder, 'HEAD').has(one)).toBe(false)
  } finally {
    await repo.remove()
  }
})
it('M07 learns from the reports how long each file takes, without the build that the first browser waits for', () => {
  const lasted = (file: string, all: number, its: number): string =>
    report(file).replace('<testsuite ', `<testsuite time="${all}" `).replace('<testcase ', `<testcase time="${its}" `)
  expect(secondsIn([lasted(one, 50, 6), lasted(two, 0.4, 0.3)])).toEqual({ [one]: 16 })
})
it('M07 leaves out on GitHub only the files that need a Mac or the public Office files, all of which are there', () => {
  const files = discover(ourRepository, false),
    without = (place: string | undefined, hasPublicFiles: boolean) => {
      const run = new Set(runnable(files, place, hasPublicFiles))
      return files.filter((file) => !run.has(file))
    }
  expect(without(undefined, true)).toEqual([])
  expect(without('github', false)).toEqual(Object.keys(needsMore))
  const publicFiles = without(undefined, false)
  expect(publicFiles).toHaveLength(6)
  expect(without('github', true)).toEqual(Object.keys(needsMore).filter((file) => !publicFiles.includes(file)))
  expect(() => runnable(files, 'elsewhere', true)).toThrow(InvalidRun)
})
it('M07 asks a partial run for the verified cases of its own files only', () => {
  const verified = { [one]: [['M07 works']], [two]: [['M07 is renamed']] },
    ran = { [one]: [['M07 works']], [two]: [['M07 has a new name']] }
  expect(missingCases(verifiedIn(verified, [one]), ran)).toEqual([])
  expect(missingCases(verifiedIn(verified, [one, two]), ran)).toEqual([[two, 'M07 is renamed']])
})
it('M07 goes on after a file that breaks in a share, and names every failing test for GitHub', async () => {
  const repo = await SmallRepository.make(),
    summary = join(repo.folder, 'summary.md'),
    fails = (what: string) => `import { expect, it } from 'vitest'\nit('M07 fails', () => { ${what} })\n`,
    crashing = 'packages/checks/src/access/crashing.test.ts',
    wrong = 'packages/doc/src/model/wrong.test.ts'
  try {
    await repo.put({
      'packages/checks/factory/runtime/seconds.json': '{}',
      [crashing]: fails("throw new RangeError('no such program | here')"),
      [wrong]: fails('expect(1).toBe(2)'),
    })
    const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts'),
      ran = await run(process.execPath, ['--no-env-file', '--no-install', runner, '--share=1/1', '--workers=1'], {
        in: repo.folder,
        env: { ...process.env, GITHUB_STEP_SUMMARY: summary },
      }),
      told = await readFile(summary, 'utf8')
    expect(ran.code).not.toBe(0)
    for (const file of [crashing, wrong]) {
      expect(ran.out).toContain(`::error file=${file}::M07 fails: `)
      expect(told).toContain(`| ${file} | M07 fails | `)
    }
    expect(told.trim().split('\n')).toHaveLength(4)
  } finally {
    await repo.remove()
  }
})
