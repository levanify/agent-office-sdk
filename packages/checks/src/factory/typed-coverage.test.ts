import { expect, it } from 'vitest'
import { coverageGap } from '../../factory/release/original-review.ts'
import type { Ran } from '../../factory/release/standing.ts'
it('M04 requires the separate SDK, paging and transport results for T13', () => {
  const cases = [
    {
      file: 'packages/core/src/define/action-client.test.ts',
      title: 'T13 keeps a prepared edit unchanged across ambiguous retries [cap:WORK-K1]',
    },
    {
      file: 'packages/core/src/define/action-client.test.ts',
      title: 'T13 validates both directions without dispatching unknown fields [cap:WORK-K1]',
    },
    {
      file: 'packages/core/src/define/action-client.test.ts',
      title: 'T13 preserves transport failures and rejects non-JSON edit data before a call [cap:WORK-K1]',
    },
    {
      file: 'packages/checks/src/server/typed-actions.test.ts',
      title: 'T13 restores one acknowledged revision after a lost typed reply and a concurrent edit [cap:WORK-K1]',
    },
    {
      file: 'packages/core/src/define/action-data.test.ts',
      title: 'T13 refuses circular or over-deep data before dispatch and accepts shared values [cap:WORK-K1]',
    },
    {
      file: 'packages/checks/src/server/typed-pages.test.ts',
      title: 'T13 pages an oversized reply across typed transports and rejects stale or foreign cursors [cap:WORK-K1]',
    },
    {
      file: 'packages/checks/src/server/installed-actions.test.ts',
      title: 'T13 retries through the public entry point of an offline SDK installation [cap:WORK-K1]',
    },
  ]
  const passed: Ran[] = cases.map((test) => ({ ...test, state: 'passed' }))
  expect(coverageGap('T13', passed)).toBeUndefined()
  for (const test of passed) {
    const rest = passed.filter((entry) => entry !== test)
    for (const run of [rest, [...rest, { ...test, file: 'other.test.ts' }], [...passed, test]]) {
      expect(coverageGap('T13', run)).toContain(test.title)
    }
    expect(coverageGap('T13', [...rest, { ...test, state: 'failed' }])).toContain(test.title)
  }
})
