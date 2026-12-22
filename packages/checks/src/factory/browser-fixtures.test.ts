import { expect, it } from 'vitest'
import { fixturesOf } from '../../factory/expanded/fixtures.ts'

const browser = 'packages/checks/src/beside-chat/pdf-rotation.test.ts'
const linked = '../server/placed-pdf.cases.ts'
const use = "import { placed } from '../server/placed-pdf.cases.ts'"

it('M04 binds direct browser use of a service fixture without adding its dependencies [cap:WORK-G1]', async () => {
  expect([...(await fixturesOf(browser, use))]).toEqual(['packages/checks/src/server/placed-pdf.cases.ts'])
  const typed = "import { type Size, placed } from '../server/placed-pdf.cases.tsx'"
  expect([...(await fixturesOf(browser + 'x', typed))]).toEqual(['packages/checks/src/server/placed-pdf.cases.tsx'])
})
it('M04 keeps transitive, type-only and non-test imports outside browser fixture evidence [cap:WORK-G1]', async () => {
  for (const text of [
    JSON.stringify(use),
    'export ' + use.slice(7),
    "import '../server/placed-pdf.cases.ts'",
    use.replace('import', 'import type'),
    use.replace('placed }', 'type placed }'),
    ...[
      '../server/images/placed-pdf.cases.ts',
      '../server/../server/placed-pdf.cases.ts',
      '../../server/placed-pdf.cases.ts',
      '../other/placed-pdf.cases.ts',
      '../../../pdf/src/file/placed-pdf.cases.ts',
    ].map((path) => use.replace(linked, path)),
  ])
    expect([...(await fixturesOf(browser, text))]).toEqual([])
  for (const name of [
    'packages/pdf/src/beside-chat/pdf-rotation.test.ts',
    'packages/checks/src/beside-chat/rotation.cases.ts',
    'packages/checks/src/server/pdf-rotation.test.ts',
  ]) {
    expect([...(await fixturesOf(name, use))]).toEqual([])
  }
})
