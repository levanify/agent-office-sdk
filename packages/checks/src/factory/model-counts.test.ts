import { expect, it } from 'vitest'
import { modelCounts } from '../../factory/release/model-counts.ts'

const build = 'a'.repeat(40)
const models = ['1'.repeat(16), '2'.repeat(16)]
const changes = {
  numbers: 9,
  'formulas copied': 3,
  references: 2,
  names: 2,
  steering: 1,
  'into the model': 1,
  circles: 2,
  compared: 20,
}
const chain = (seed: number) => ({ seed, model: models[seed % models.length], steps: 20, counts: changes })
const batch = (first: number, size: number) => ({
  build,
  models,
  first,
  size,
  chains: Array.from({ length: size }, (_, i) => chain(first + i)),
})

it('N02 M04 requires ten thousand accepted changes per model and resumes by seed [cap:WORK-G1]', () => {
  const first = batch(1, 999),
    last = batch(1000, 1)
  expect(modelCounts(build, models, [first])).toMatchObject({ complete: false, nextSeed: 1000 })
  expect(modelCounts(build, models, [first, last])).toMatchObject({
    complete: true,
    nextSeed: 1001,
    rows: [{ accepted: 10000 }, { accepted: 10000 }],
  })
  const short = { ...last, chains: [{ ...chain(1000), counts: { ...changes, numbers: 8, refused: 1 } }] }
  expect(modelCounts(build, models, [first, short, batch(1001, 1)])).toMatchObject({
    complete: false,
    rows: [{ accepted: 9999 }, { accepted: 10020 }],
  })
})

it('N02 M04 excludes refusals, immediate reversals and unchecked undo from the comparison floor [cap:WORK-G1]', () => {
  const counts = { ...changes, numbers: 4, refused: 2, undone: 3, 'new circles taken back': 1 }
  const one = { ...batch(1, 1), chains: [{ ...chain(1), counts }] }
  expect(modelCounts(build, models, [one])).toMatchObject({
    complete: false,
    rows: [{ accepted: 0 }, { accepted: 14, compared: 20, refused: 2, undone: 3, reverted: 1 }],
  })
  const narrow = {
    ...batch(1, 1000),
    chains: batch(1, 1000).chains.map((row) => ({ ...row, counts: { numbers: 20, compared: 20 } })),
  }
  const uniform = modelCounts(build, models, [narrow])
  expect(uniform).toMatchObject({
    complete: false,
    rows: [{ accepted: 10000 }, { accepted: 10000 }],
  })
  for (const row of uniform.rows) {
    expect(row.missing).toContain('names')
    expect(row.missing).toContain('references')
  }
})

it('N02 M04 refuses incomplete or recycled runs and changes of model or revision [cap:WORK-G1]', () => {
  const first = batch(1, 2)
  for (const runs of [
    [batch(0, 2)],
    [first, first],
    [first, batch(4, 1)],
    [{ ...first, build: 'b'.repeat(40) }],
    [{ ...first, models: models.toReversed() }],
    [{ ...first, size: 3 }],
    [batch(1, 0)],
  ]) {
    expect(() => modelCounts(build, models, runs)).toThrow()
  }
  for (const bad of [
    { ...chain(1), model: models[0] },
    { ...chain(1), seed: 2147483647 },
    { ...chain(1), wrong: 'difference' },
    { ...chain(1), steps: 19 },
    { ...chain(1), counts: { ...changes, compared: 19 } },
    { ...chain(1), counts: { ...changes, refused: 1 } },
    { ...chain(1), counts: { ...changes, undone: -1, refused: 1 } },
    { ...chain(1), counts: { ...changes, 'new circles taken back': 21 } },
    { ...chain(1), counts: { compared: 20, invented: 20 } },
  ]) {
    expect(() => modelCounts(build, models, [{ ...first, chains: [bad, chain(2)] }])).toThrow()
  }
  expect(() => modelCounts(build, [], [])).toThrow()
  expect(() => modelCounts(build, ['1'.repeat(16), '1'.repeat(16)], [])).toThrow()
})
