import { describe, expect, it } from 'vitest'
import { fewest, kindOf, makeShorter, playChain } from './frame.ts'
import { breaksAtThree } from './made-to-fail.ts'

describe('a long run that fails', () => {
  it('M01 keeps only the steps that it takes to fail, each with the numbers that it had in the long chain', async () => {
    const opened = await breaksAtThree.opens(), chain = { seed: 5, length: breaksAtThree.length }, whole = await playChain(breaksAtThree, opened, chain), short = await makeShorter(breaksAtThree, opened, chain)
    expect(whole.steps.length).toBeGreaterThan(3)
    expect(short?.steps).toHaveLength(3)
    expect(short?.wrong).toBe(whole.wrong)
    expect((await playChain(breaksAtThree, opened, chain, short?.steps)).wrong).toBe(whole.wrong)
  })
  it('M01 does the same twice from one seed, and something else from another', async () => {
    const opened = await breaksAtThree.opens(), play = (seed: number) => playChain(breaksAtThree, opened, { seed, length: 40 }), [first, again, other] = [await play(7), await play(7), await play(8)]
    expect(again).toEqual(first)
    expect(other).not.toEqual(first)
  })
  it('M01 does not follow another fault while it makes a chain shorter, and finds faults that need two steps far apart', async () => {
    expect(kindOf('Sheet1!B12 shows 3, and not 4\nmore')).toBe(kindOf('Sheet1!B7 shows 12, and not 99'))
    expect(kindOf('The file has faults: "a"')).not.toBe(kindOf('The undo was refused'))
    expect(await fewest(Array.from({ length: 50 }, (_, i) => i), (kept) => Promise.resolve(kept.includes(3) && kept.includes(44)))).toEqual([3, 44])
  })
})
