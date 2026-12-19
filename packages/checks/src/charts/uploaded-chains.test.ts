import { describe, expect, it } from 'vitest'
import { runUploadedChain } from './uploaded-chains.ts'

describe('chains of edits on charts that somebody uploaded', () => {
  it.each([['slide', 'deck', 30], ['document', 'text', 30], ['sheet', 'sheet', 20]] as const)('H13 S04 edits on a %s keep foreign parts, formulas, tables and links, and two authors at once end the same in either order', (_, where, chains) => {
    let both = 0
    for (let seed = 1; seed <= chains; seed++) {
      const ran = runUploadedChain(seed, 8, where)
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      both += ran.both
    }
    expect(both).toBeGreaterThan(10)
  }, 400_000)
})
