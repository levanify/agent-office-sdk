import { describe, expect, it } from 'vitest'
import { runChain } from './run-chain.ts'

describe('chains of chart edits', () => {
  it('H04 every step of 400 random chains gives a whole chart that reads back the same and can be undone', () => {
    let steps = 0
    for (let seed = 1; seed <= 400; seed++) {
      const ran = runChain(seed, 12)
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      steps += ran.steps
    }
    expect(steps).toBeGreaterThan(2_400)
  }, 240_000)
  it('H12 chains of edits on the sheets of a workbook survive saving and opening, with rows, columns and cells changing in between', () => {
    for (let seed = 1; seed <= 120; seed++) expect(runChain(seed, 12, undefined, 'workbook').wrong, `chain ${seed}`).toBeUndefined()
  }, 240_000)
  it('H12 chains of edits in a document survive saving and opening, with text and tables changing in between', () => {
    for (let seed = 1; seed <= 60; seed++) expect(runChain(seed, 12, undefined, 'document').wrong, `chain ${seed}`).toBeUndefined()
  }, 240_000)
  it('H12 chains of edits on a slide survive saving and opening, and undo gives the same file', () => {
    for (let seed = 1; seed <= 30; seed++) expect(runChain(seed, 12, undefined, 'deck').wrong, `chain ${seed}`).toBeUndefined()
  }, 240_000)
})
