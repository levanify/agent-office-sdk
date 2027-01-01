import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { UserText } from '@office/core'
import { besideNumber, inFileOrder, wordsAround, type PlaceInFile } from './place-said.ts'

const around = (before: string, marked: string, after: string): string =>
  wordsAround({ text: `${before}${marked}${after}`, from: before.length, to: before.length + marked.length })
it('U05 words around a number are cut short between words, and the number stays whole', () => {
  expect(around('We expect revenue of ', '582 million', ' next year')).toBe(
    'We expect revenue of 582 million next year',
  )
  expect(
    around(
      'After a slow first half and a much better autumn we now expect revenue of ',
      '582 million',
      ' in the year that ends in March',
    ),
  ).toBe('\u2026expect revenue of 582 million in the year that\u2026')
})
it('U05 the words are never longer than a line, even without spaces', () => {
  for (const [before, marked, after] of [
    ['a'.repeat(200), '5', 'b'.repeat(200)],
    ['', 'word '.repeat(60), ''],
    ['one two three '.repeat(20), '1,200', ''],
    ['', '1,200', ' one two three'.repeat(20)],
  ] as const)
    expect(Array.from(around(before, marked, after)).length).toBeLessThanOrEqual(51)
})
it('U05 a number that stands alone has no words beside it', () => {
  expect(besideNumber({ text: ' 582 ', from: 1, to: 4 })).toBe(undefined)
  expect(besideNumber({ text: 'EUR 582', from: 4, to: 7 })).toEqual({ text: 'EUR 582', from: 4, to: 7 })
})
it('U05 places stand in the order of the file, and those that are gone come last', () => {
  const places = new Map<string, PlaceInFile>([
    ['b', { order: [2, 1], names: ['table 1', 'B3'] }],
    ['a', { order: [2], names: ['table 1'] }],
    ['c', { order: [10], names: ['paragraph 3'], words: { text: 'Costs were 12', from: 11, to: 13 } }],
  ])
  expect(
    inFileOrder(
      ['x', 'c', 'b', 'a'].map((at) => ({ at: Schema.decodeUnknownSync(UserText)(at) })),
      (at) => places.get(at),
    ).map((p) => [p.said, p.gone]),
  ).toEqual([
    ['Table 1', false],
    ['Table 1, B3', false],
    ['Costs were 12', false],
    ['Its place is gone', true],
  ])
})
