import { expect, it } from 'vitest'
import { modelCounts, modelPartitions, orderedModelBatch } from '../../factory/release/model-counts.ts'

const build = 'a'.repeat(40)
const models = ['1'.repeat(16), '2'.repeat(16), '3'.repeat(16)]
const history = { build, models, first: 2, size: 7 }
const chain = (seed: number) => ({
  seed,
  model: models[seed % models.length],
  steps: 20,
  counts: { numbers: 19, undone: 1, compared: 20 },
})
const batch = (n: number) => modelPartitions(history, n).map((part) => part.map(chain))

it('N02 M04 matches serial results after a mid-rotation restart with workers finishing out of order [cap:WORK-G1]', () => {
  const expected = { ...history, chains: Array.from({ length: 7 }, (_, i) => chain(i + 2)) }
  for (const n of [1, 2, 3, 4]) {
    const parts = batch(n)
    expect(parts.every((part) => part.length > 0)).toBe(true)
    expect(parts.length).toBeLessThanOrEqual(n)
    for (const model of models)
      expect(parts.filter((part) => part.some((entry) => entry.model === model))).toHaveLength(1)
    const combined = orderedModelBatch(history, parts.toReversed())
    expect(combined).toEqual(expected)
    expect(modelCounts(build, models, [{ ...history, first: 1, size: 1, chains: [chain(1)] }, combined]).nextSeed).toBe(
      9,
    )
  }
  expect(modelPartitions({ ...history, size: 1 }, 4)).toEqual([[2]])
  expect(() => modelPartitions({ ...history, first: 2147483646 }, 2)).toThrow()
})
it('N02 M04 rejects missing, overlapping, mismatched and interrupted comparison results [cap:WORK-G1]', () => {
  const rows = batch(1).flat()
  for (const wrong of [
    rows.slice(1),
    [...rows, chain(2)],
    [chain(1), ...rows.slice(1)],
    [{ ...chain(2), steps: 19 }, ...rows.slice(1)],
    [{ ...chain(2), model: models[0] }, ...rows.slice(1)],
    [{ ...chain(2), counts: { numbers: 20, compared: 19 } }, ...rows.slice(1)],
  ])
    expect(() => orderedModelBatch(history, [wrong])).toThrow()
})
