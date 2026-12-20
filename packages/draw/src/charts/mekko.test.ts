import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { mekko } from './mekko.ts'

describe('variable-width stacks', () => {
  const columns = [{ label: 'A', values: [30, 10] }, { label: 'B', values: [10, 50] }]
  it('D04 conserves each segment area and shares column edges', () => {
    const plan = mekko({ mode: 'percent', series: ['One', 'Two'], columns })
    if (isRefusal(plan)) throw new Error(plan.message)
    const [a, b] = plan.columns
    expect([a?.width, b?.width, b?.left]).toEqual([0.4, 0.6, 0.4])
    expect(plan.columns.map((c) => c.width * (c.segments[0]?.height ?? 0))).toEqual([expect.closeTo(0.3), expect.closeTo(0.1)])
    expect(b?.segments[1]?.top).toBeCloseTo(0)
  })
  it('D04 weights units by independent widths and keeps the mean when folding smaller columns', () => {
    const units = { mode: 'units', series: ['Price'], columns: [{ label: 'A', width: 2, values: [5] }, { label: 'B', width: 3, values: [10] }] } as const
    expect(mekko(units)).toMatchObject({ mean: 8 })
    expect(mekko({ ...units, order: 'width', otherAfter: 1 })).toMatchObject({ mean: 8, columns: [{ label: 'B' }, { label: 'Other' }] })
    expect(mekko({ ...units, columns: [...units.columns, { label: 'C', width: 1, values: [8] }], otherAfter: 1 })).toMatchObject({ mean: 8, columns: [{ label: 'A' }, { label: 'Other', total: 9.5 }] })
  })
  it('D04 rejects missing widths, ragged arrays and undefined shares', () => {
    for (const col of [columns, [{ label: 'X', width: 10, values: [2] }]]) expect(mekko({ mode: 'units', columns: col, series: ['One', 'Two'] })).toHaveProperty('refused', 'invalid')
    expect(mekko({ mode: 'percent', columns: [{ label: 'X', values: [0] }], series: ['One'] })).toHaveProperty('refused', 'invalid')
  })
})
