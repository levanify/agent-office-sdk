import { expect, it } from 'vitest'
import { covered, uncovered } from './covered-words.ts'

it('L03 covers only the words whose number is lost, wherever the piece begins and ends', () => {
  const text = 'Debt of 8431 now', lost = [{ from: 8, to: 12 }]
  expect(covered(text, lost)).toHaveLength(text.length)
  expect(uncovered(covered(text, lost))).toBe('Debt of [number missing] now')
  expect(uncovered(covered('84', lost, 8) + covered('31 now', lost, 10))).toBe('[number missing] now')
  expect(uncovered(covered(text, lost).slice(10))).toBe(' now')
  expect(uncovered(covered(text, []))).toBe(text)
})
