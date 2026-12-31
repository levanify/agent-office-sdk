import { globSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { must } from '../../factory/closed/programs.ts'
import { fixturesOf } from '../../factory/expanded/fixtures.ts'
import { ourRepository } from './small-repository.ts'

it('M04 collects every suite and runs pure case builders through a direct suite import', async () => {
  const output = await must(
    process.execPath,
    ['--no-env-file', '--no-install', 'packages/checks/factory/runtime/tests.ts', '--list'],
    { in: ourRepository },
  )
  const listed = new Set(output.trim().split(/\r?\n/))
  const leftOut = (path: string): boolean =>
    listed.has(`Left out ${path}, because it needs the public Office files in reference/`)
  const paths = globSync(['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}'], {
    cwd: ourRepository,
  })
  const expected = paths.filter((path) => !path.startsWith('packages/checks/src/speed/'))
  const linked = new Set<string>()
  for (const path of expected) {
    const source = await readFile(join(ourRepository, path), 'utf8')
    if (listed.has(path) && path.includes('.test.') && source.includes('.cases.')) {
      for (const one of await fixturesOf(path, source)) linked.add(one)
    }
  }
  const suites: string[] = []
  for (const path of expected) {
    if (
      linked.has(path) &&
      path.includes('.cases.') &&
      !(await readFile(join(ourRepository, path), 'utf8')).includes('vitest')
    )
      continue
    suites.push(path)
  }
  expect([...listed].filter((path) => !suites.includes(path) && !path.startsWith('Left out '))).toEqual([])
  expect(suites.filter((path) => !listed.has(path) && !leftOut(path))).toEqual([])
})
