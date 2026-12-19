import { describe, expect, it } from 'vitest'
import { startOf, startsOfOne } from './chain-starts.ts'
import { runChain } from './run-chain.ts'

const everyKind = [3, 8, 11, 12, 14, 17, 30, 37, 40, 51, 52, 63, 64, 66, 84, 89, 91, 96, 118, 133], wrongOnce = [161, 392, 534, 636, 646, 690, 767, 936]

describe('chains of document edits', () => {
  it('W01 every step of a random chain saves, undoes, redoes, and gives the same on another copy, and leaves links, comments and hidden words as they should be', () => {
    const starts = startsOfOne(), kinds = new Set<string>()
    for (const seed of [...everyKind, ...wrongOnce]) expect(runChain(seed, 15, startOf(starts, seed), (_file, edit) => { kinds.add(edit) }).wrong, `chain ${seed}`).toBeUndefined()
    expect(kinds.size).toBeGreaterThan(42)
  }, 900_000)
})
