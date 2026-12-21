import { expect, it } from 'vitest'
import { coverageGap } from '../../factory/release/original-review.ts'
import type { Ran } from '../../factory/release/standing.ts'

it('M04 requires both audit histories to accept P07', () => {
  const expected = [
    {
      file: 'packages/checks/src/server/sharing-history.test.ts',
      title: 'P07 records only approved sharing changes and the recovery of a last-owner departure [cap:ACTION-SHARE]',
    },
    {
      file: 'packages/checks/src/server/sharing-history.test.ts',
      title: 'P07 attributes team, workspace role and file move records to the acting session [cap:ACTION-SHARE]',
    },
  ]
  const passed: Ran[] = expected.map((example) => ({ ...example, state: 'passed' }))
  expect(coverageGap('P07', passed)).toBeUndefined()
  for (const missing of passed)
    expect(
      coverageGap(
        'P07',
        passed.filter((test) => test !== missing),
      ),
    ).toContain(missing.title)
})
