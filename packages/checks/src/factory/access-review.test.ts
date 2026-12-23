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

it('M04 withholds S05 when even one imported workbook control is absent', () => {
  const fixtures = [
    {
      file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
      title:
        'S05 refuses structural edits when a worksheet extension has no URI of its own [cap:CMD-SPREADSHEET-INSERT-ROWS]',
    },
    {
      file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
      title: 'S05 refuses a shift when only a nested element has a recognized URI [cap:CMD-SPREADSHEET-INSERT-ROWS]',
    },
    {
      file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
      title:
        'S05 names unrecognized worksheet extensions and form controls when refusing shifts [cap:CMD-SPREADSHEET-INSERT-ROWS]',
    },
    {
      file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
      title:
        'S05 keeps rows, columns, individual cells and moved cells intact around slicers, pivots and newer charts [cap:CMD-SPREADSHEET-INSERT-ROWS]',
    },
    {
      file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
      title:
        'S05 still shifts a workbook with a recognized extension and list whitespace [cap:CMD-SPREADSHEET-INSERT-ROWS]',
    },
  ]
  const passed: Ran[] = fixtures.map((example) => ({ ...example, state: 'passed' }))
  expect(coverageGap('S05', passed)).toBeUndefined()
  for (const missing of passed) {
    expect(
      coverageGap(
        'S05',
        passed.filter((test) => test !== missing),
      ),
    ).toContain(missing.title)
  }
})
