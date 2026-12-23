import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { run } from '../../factory/closed/programs.ts'
import { discover } from '../../factory/runtime/discovery.ts'
import { missingCases, verifiedIn } from '../../factory/runtime/inventory.ts'
import { InvalidRun } from '../../factory/runtime/junit.ts'
import { onlyOnAMac, runnable } from '../../factory/runtime/mac-only.ts'
import { knownSeconds, putTogether, shareOf, sharesOf } from '../../factory/runtime/shares.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

const report = (file: string, state = ''): string =>
  `<testsuites tests="1" failures="${state === '' ? 0 : 1}" skipped="0"><testsuite name="${file}" file="${file}" tests="1" failures="${state === '' ? 0 : 1}" skipped="0"><testcase name="M07 works" classname="" file="${file}">${state}</testcase></testsuite></testsuites>`
const one = 'packages/doc/src/one.test.ts',
  two = 'packages/doc/src/two.test.ts'

it('M07 gives every test file to exactly one share, and no share much more work than another', () => {
  const files = discover(ourRepository, false),
    seconds = knownSeconds(ourRepository),
    shares = sharesOf(files, seconds, 12),
    totals = shares.map((share) => share.reduce((sum, file) => sum + (seconds[file] ?? 2), 0))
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
it('M07 runs all twelve shares on GitHub without write access, and asks at the end whether every file ran', async () => {
  const workflow = z
      .object({
        permissions: z.strictObject({ contents: z.literal('read') }),
        jobs: z.object({
          share: z.object({
            strategy: z.object({ matrix: z.object({ share: z.array(z.int()) }) }),
            steps: z.array(z.object({ uses: z.string().optional(), run: z.string().optional() })),
          }),
          together: z.object({ needs: z.literal('share'), steps: z.array(z.object({ run: z.string().optional() })) }),
        }),
      })
      .parse(Bun.YAML.parse(await readFile(join(ourRepository, '.github/workflows/every-test.yml'), 'utf8'))),
    { share, together } = workflow.jobs
  expect(share.strategy.matrix.share).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12])
  expect(share.steps.flatMap((step) => step.run ?? []).join('\n')).toContain(
    '--on=github --share=${{ matrix.share }}/12',
  )
  for (const { uses } of share.steps) if (uses !== undefined) expect(uses).toMatch(/@[a-f0-9]{40}$/)
  expect(together.steps.flatMap((step) => step.run ?? []).join('\n')).toContain('factory/shares.ts --on=github')
})
it('M07 leaves out on GitHub only the files that need a Mac, all of which are there', () => {
  const files = discover(ourRepository, false)
  expect(files).toEqual(expect.arrayContaining(Object.keys(onlyOnAMac)))
  expect(runnable(files, undefined)).toEqual(files)
  expect(files.filter((file) => !runnable(files, 'github').includes(file))).toEqual(Object.keys(onlyOnAMac))
  expect(() => runnable(files, 'elsewhere')).toThrow(InvalidRun)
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
