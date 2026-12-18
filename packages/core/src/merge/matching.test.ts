import { expect, it } from 'vitest'
import { likeness, longestRun, pairLines, type LineToMatch } from './matching.ts'

const lines = (...all: readonly string[]): readonly LineToMatch[] => all.map((print) => ({ print, words: print.split(' ').filter((w) => w !== '') }))

it('F11 rows that stay, rows that come in and rows that go are told apart', () => {
  const its = pairLines(lines('Head', 'North 1 2', 'South 3 4', 'West 5 6', 'Total'), lines('Head', 'East 9 9', 'North 1 2', 'West 5 6', 'Total'))
  expect(its.oldOf).toEqual([0, undefined, 1, 3, 4])
  expect(its.gone).toEqual([2])
  expect(its.moved).toEqual([])
})
it('F11 a row that moved and changed one number is still the same row', () => {
  const its = pairLines(lines('Head', 'North a b 1', 'South c d 3', 'West e f 5', 'Total'), lines('Head', 'South c d 3', 'West e f 5', 'North a b 8', 'Total'))
  expect(its.oldOf).toEqual([0, 2, 3, 1, 4])
  expect(its.moved).toEqual([3])
  expect(its.gone).toEqual([])
})
it('F11 a row with another name and another number in the same place is a guess, and says so', () => {
  const its = pairLines(lines('Head', 'North 1', 'South 3'), lines('Head', 'Asia 9', 'South 3'))
  expect(its.oldOf).toEqual([0, 1, 2])
  expect(its.unsure).toEqual([1])
})
it('F11 two rows that are the same, of which one changed, are named as twins', () => {
  const its = pairLines(lines('Head', 'Rent 5', 'Rent 5', 'Total'), lines('Head', 'Rent 5', 'Rent 7', 'Total'))
  expect(its.oldOf).toEqual([0, 1, 2, 3])
  expect(its.twins).toEqual([{ old: [1, 2], now: [1] }])
})
it('F11 an identity that the program kept is worth more than what is written there', () => {
  const old = [{ id: 's1', print: 'A', words: ['A'] }, { id: 's2', print: 'B', words: ['B'] }], now = [{ id: 's2', print: 'A', words: ['A'] }, { id: 's1', print: 'B', words: ['B'] }]
  expect(pairLines(old, now).oldOf).toEqual([1, 0])
})
it('F11 nothing in common, nothing at all and empty lines are no surprise', () => {
  expect(pairLines([], lines('A')).oldOf).toEqual([undefined])
  expect(pairLines(lines('A'), []).gone).toEqual([0])
  expect(pairLines(lines('A', '', '', 'B'), lines('A', '', 'B')).oldOf).toEqual([0, 1, 3])
  expect(likeness([], [])).toBe(1)
  expect([...longestRun([3, 1, 2])].sort((a, b) => a - b)).toEqual([1, 2])
})
it('F11 a hundred thousand rows with one in the middle that went are matched at once', () => {
  const old = lines(...Array.from({ length: 100_000 }, (_, i) => `Row ${i} ${i * 7}`)), its = pairLines(old, old.filter((_, i) => i !== 50_000))
  expect(its.gone).toEqual([50_000])
  expect(its.oldOf[99_998]).toBe(99_999)
})
