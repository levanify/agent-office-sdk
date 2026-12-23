import { expect, it } from 'vitest'
import { differences, tableOf } from '../../factory/pace/compare.ts'

const what = 'deck: open',
  runs = (...times: readonly number[]) => times.map((time) => ({ [what]: time })),
  isSlower = (before: readonly number[], after: readonly number[]) =>
    differences(runs(...before), runs(...after)).map((row) => row.isSlower)

it('M04 finds work that became slower, and does not mistake a disturbed round for it', () => {
  expect(isSlower([10, 10.2, 10.1], [13, 13.1, 13.2])).toEqual([true])
  expect(isSlower([10, 10.2, 10.1], [10.1, 10, 30])).toEqual([false])
  expect(isSlower([10, 10.2, 10.1], [5, 5.1, 5.2])).toEqual([false])
  expect(isSlower([10, 14, 19], [13, 20, 14])).toEqual([false])
})
it('M04 leaves out work that the older version could not do, and shows both numbers of the rest', () => {
  const rows = differences(runs(10, 10, 10), [{ [what]: 20, 'deck: new work': 5 }])
  expect(rows.map((row) => row.what)).toEqual([what])
  expect(tableOf(rows)).toContain('| deck: open | 10.0 ms | 20.0 ms | +100% | 0% | **more than before** |')
})
