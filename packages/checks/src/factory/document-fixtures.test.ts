import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { fixturesOf } from '../../factory/expanded/fixtures.ts'
import { ourRepository } from './small-repository.ts'

const fixture = 'packages/doc/src/layout/section-widths.cases.ts'
const from = 'packages/doc/src/read/visible-picture.test.ts'
const path = '../layout/section-widths.cases.ts'
const value = "import { done } from '../layout/section-widths.cases.ts'"

it('M04 binds document readers to the exact section widths case builder they import [cap:WORK-G1]', async () => {
  const actual = await readFile(join(ourRepository, from), 'utf8')
  expect([...(await fixturesOf(from, actual))]).toEqual([fixture])
  expect([...(await fixturesOf(from, value.replace('{ done }', '{ type Size, done as checked }')))]).toEqual([fixture])
})
it('M04 excludes type imports, transitive dependencies and other paths from document reader evidence [cap:WORK-G1]', async () => {
  for (const source of [
    JSON.stringify(value),
    value.replace('import', 'export'),
    value.replace('import', 'import type'),
    value.replace('done', 'type Size'),
    "import '../layout/section-widths.cases.ts'",
    "const call = import('../layout/section-widths.cases.ts')",
    ...[
      '../layout/other.cases.ts',
      '../layout/section-widths.ts',
      '../layout/section-widths.test.ts',
      '../layout/section-widths.cases.tsx',
      '../layout/../layout/section-widths.cases.ts',
      './../layout/section-widths.cases.ts',
      '../../src/layout/section-widths.cases.ts',
      '../read/section-widths.cases.ts',
    ].map((p) => value.replace(path, p)),
  ])
    expect([...(await fixturesOf(from, source))]).toEqual([])
  for (const other of [
    'packages/doc/src/layout/visible-picture.test.ts',
    'packages/doc/src/read/helpers/visible-picture.test.ts',
    'packages/doc/src/read/visible-picture.ts',
    'packages/doc/src/read/visible-picture.cases.ts',
    'packages/doc/src/read/visible-picture.test.tsx',
    'packages/deck/src/read/visible-picture.test.ts',
    'packages/checks/src/read/visible-picture.test.ts',
  ]) {
    expect([...(await fixturesOf(other, value))]).toEqual([])
  }
})
