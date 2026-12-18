import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { runChain } from './run-chain.ts'
import { sampleDocument } from './sample-document.ts'
import { markedDocument } from './still-true.ts'
import { trackedDocument } from './tracked-document.ts'

describe('chains of document edits', () => {
  it.each([1, 51, 101, 151, 201, 251])('W01 every step of 50 random chains from number %i saves, undoes, redoes, and gives the same on another copy, and leaves links, comments and hidden words as they should be', (first) => {
    const starts = [sampleDocument(), trackedDocument(), doc.empty('Empty'), markedDocument()]
    let steps = 0
    for (let seed = first; seed < first + 50; seed++) {
      const ran = runChain(seed, 15, starts[seed % 4] ?? starts[0] ?? new Uint8Array())
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      steps += ran.steps
    }
    expect(steps).toBeGreaterThan(400)
  }, 240_000)
})
