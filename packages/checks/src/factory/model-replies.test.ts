import { expect, it } from 'vitest'
import { checkedPartition } from '../../factory/release/model-counts.ts'

it('N02 M04 refuses replies from another revision, model order, seed range or worker [cap:WORK-G1]', () => {
  const build = 'a'.repeat(40),
    models = ['1'.repeat(16), '2'.repeat(16)]
  const header = { build, models, first: 9, size: 3 }
  const request = { header, workers: 2, index: 1 }
  const chains = [9, 11].map((seed) => ({ seed, model: models[1], steps: 20, counts: { numbers: 20, compared: 20 } }))
  const valid = { ...request, chains }
  expect(checkedPartition(request, valid)).toEqual(chains)
  for (const reply of [
    { ...valid, header: { ...header, build: 'b'.repeat(40) } },
    { ...valid, header: { ...header, models: models.toReversed() } },
    { ...valid, header: { ...header, first: 8 } },
    { ...valid, header: { ...header, size: 2 } },
    { ...valid, workers: 3 },
    { ...valid, index: 0 },
    { ...valid, chains: chains.toReversed() },
    { ...valid, chains: chains.slice(0, 1) },
    { ...valid, chains: [...chains, ...chains] },
    { ...valid, extra: 'invalid' },
    null,
  ])
    expect(() => checkedPartition(request, reply)).toThrow()
})
