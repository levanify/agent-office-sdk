import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { runChain } from './run-chain.ts'
import { sampleDocument } from './sample-document.ts'
import { trackedDocument } from './tracked-document.ts'

describe('chains of document edits', () => {
  it('W01 every step of 300 random chains saves, undoes, redoes, and gives the same on another copy', () => {
    const starts = [sampleDocument(), trackedDocument(), doc.empty('Empty')]
    let steps = 0
    for (let seed = 1; seed <= 300; seed++) {
      const ran = runChain(seed, 15, starts[seed % 3] ?? starts[0] ?? new Uint8Array())
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      steps += ran.steps
    }
    expect(steps).toBeGreaterThan(2_500)
  }, 240_000)
})
