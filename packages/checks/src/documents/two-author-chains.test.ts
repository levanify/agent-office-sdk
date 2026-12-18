import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { sampleDocument } from './sample-document.ts'
import { trackedDocument } from './tracked-document.ts'
import { runEarlierUndone, runTwoAuthors } from './two-author-chains.ts'
import { inBothOrders } from './two-authors.ts'

describe('random chains of two authors', () => {
  const starts = [sampleDocument(), trackedDocument(), doc.empty('Empty')], startFor = (seed: number): Uint8Array => starts[seed % 3] ?? sampleDocument()
  it('E02 ends the same in both orders, or says that both changed one place, and takes back the first alone', () => {
    let both = 0, undone = 0
    for (let seed = 1; seed <= 45; seed++) {
      const ran = runTwoAuthors(seed, 8, startFor(seed))
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      both += ran.both
      undone += ran.undone
    }
    expect(Math.min(both, undone)).toBeGreaterThan(80)
  }, 300_000)
  it('E08 takes back an earlier change after later ones, and leaves what the later ones alone would have made', () => {
    let undone = 0
    for (let seed = 1; seed <= 30; seed++) {
      const ran = runEarlierUndone(seed, 8, startFor(seed))
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      undone += ran.undone
    }
    expect(undone).toBeGreaterThan(60)
  }, 300_000)
  it('E02 says that two people put a chart and a paragraph in one place', () => {
    const chart = { edit: 'addChart', where: 'end', kind: 'column', title: 'Revenue', data: { labels: ['2023', '2024'], series: [{ name: 'Revenue', values: [1, 2] }] } }
    expect(inBothOrders(doc.empty('Empty'), [chart], [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Beside' }] }]).map((m) => m.kind)).toEqual(['clash', 'clash'])
  })
})
