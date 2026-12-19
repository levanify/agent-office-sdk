import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { startOf, startsOfTwo, startsWithContents } from './chain-starts.ts'
import { runEarlierUndone, runTwoAuthors, type Kind } from './two-author-chains.ts'
import { inBothOrders } from './two-authors.ts'

const pairsWrongOnce = [2, 85, 103, 104, 125, 129, 181, 210, 360, 370, 564, 680, 690], undoWrongOnce = [7, 13, 29, 564, 717]

describe('random chains of two authors', () => {
  it('E02 ends the same in both orders, or says that both changed one place, and takes back the first alone', () => {
    const starts = startsOfTwo()
    let both = 0, undone = 0
    for (const seed of [...pairsWrongOnce, 1, 3, 5, 6]) {
      const ran = runTwoAuthors(seed, 8, startOf(starts, seed))
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      both += ran.both
      undone += ran.undone
    }
    expect(Math.min(both, undone)).toBeGreaterThan(20)
  }, 900_000)
  it('E08 takes back an earlier change after later ones, and leaves what the later ones alone would have made', () => {
    const starts = startsOfTwo()
    let undone = 0
    for (const seed of [...undoWrongOnce, 2, 3, 6]) {
      const ran = runEarlierUndone(seed, 8, startOf(starts, seed))
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      undone += ran.undone
    }
    expect(undone).toBeGreaterThan(12)
  }, 900_000)
  it.each<readonly [Kind, readonly number[]]>([['across parts', [1, 4, 24, 94]], ['through files', [2, 5, 8]]])('E02 holds also %s, with references to references and styles that build on each other', (kind, seeds) => {
    const starts = startsOfTwo()
    for (const seed of seeds) expect(runTwoAuthors(seed, 8, startOf(starts, seed), kind).wrong, `chain ${seed}`).toBeUndefined()
  }, 900_000)
  it('E02 keeps a table of contents as its headings are, in both orders and after taking back', () => {
    const starts = startsWithContents()
    for (const seed of [2, 8, 21]) expect(runTwoAuthors(seed, 8, startOf(starts, seed)).wrong, `chain ${seed}`).toBeUndefined()
  }, 900_000)
  it('E02 says that two people put a chart and a paragraph in one place', () => {
    const chart = { edit: 'addChart', where: 'end', kind: 'column', title: 'Revenue', data: { labels: ['2023', '2024'], series: [{ name: 'Revenue', values: [1, 2] }] } }
    expect(inBothOrders(doc.empty('Empty'), [chart], [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Beside' }] }]).map((m) => m.kind)).toEqual(['clash', 'clash'])
  })
})
