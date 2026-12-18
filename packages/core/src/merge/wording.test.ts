import { describe, expect, it } from 'vitest'
import { wordChanges, wordingOfBoth } from './wording.ts'

const both = (before: string, main: string, draft: string): string | undefined => wordingOfBoth(before, main, draft)?.text
describe('a sentence that two people changed', () => {
  it('E11 proposes one sentence when both changed other words of it', () => {
    expect(both('Revenue grew this year, and costs fell.', 'Sales grew this year, and costs fell.', 'Revenue grew this year, and costs fell sharply.')).toBe('Sales grew this year, and costs fell sharply.')
    expect(both('a b c d e f', 'a X c d e f', 'a b c d Y Z f')).toBe('a X c d Y Z f')
    expect(both('We thank our team.', 'Today we thank our team.', 'We thank our team. Goodbye.')).toBe('Today we thank our team. Goodbye.')
    expect(both('收入今年增长了很多', '收入去年增长了很多', '收入今年增长了不少')).toBe('收入去年增长了不少')
  })
  it('E11 proposes nothing where both changed the same words, or words next to each other', () => {
    expect(both('Revenue grew this year', 'Revenue fell this year', 'Revenue rose this year')).toBeUndefined()
    expect(both('Revenue grew this year', 'Revenue slowly grew this year', 'Revenue fell this year')).toBeUndefined()
    expect(both('Our plan', 'Our big plan', 'Our new plan')).toBeUndefined()
  })
  it('E11 never makes a sentence of two new numbers, and keeps a number that only one side changed', () => {
    expect(both('Sales were 12 in the north and 14 in the south', 'Sales were 13 in the north and 14 in the south', 'Sales were 12 in the north and 15 in the south')).toBeUndefined()
    expect(both('Revenue grew 12.5% this year', 'Revenue grew 12.5% last year', 'Revenue grew 13.5% this year')).toBe('Revenue grew 13.5% last year')
  })
  it('E09 counts the same change on both sides once', () => {
    expect(both('a b c d e', 'a X c d e', 'a X c d Y')).toBe('a X c d Y')
    expect(both('a b c', 'a b c', 'a b')).toBe('a b')
    expect(both('a', 'a', 'a')).toBe('a')
  })
  it('E11 gives back the other text when its changes are made one after the other, for 2,000 random pairs', () => {
    let seed = 7
    const next = (n: number): number => { seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648; return Math.floor(seed / 65_536) % n }, sentence = (): string => Array.from({ length: next(9) }, () => ['red', 'blue', '12', '3.5', ',', 'x', '了'][next(7)]).join(next(4) === 0 ? '' : ' ')
    for (let n = 0; n < 2_000; n++) {
      const [before, after] = [sentence(), sentence()]
      expect(wordChanges(before, after).reduce((text, c) => text.slice(0, c.from) + c.text + text.slice(c.to), before)).toBe(after)
    }
  })
})
