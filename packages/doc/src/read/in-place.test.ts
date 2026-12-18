import { describe, expect, it } from 'vitest'
import { inPlace } from './in-place.ts'

describe('finding what moved', () => {
  it('E07 says that the one paragraph that moved is the one that moved, and not all the others', () => {
    expect([...inPlace([1, 2, 3, 4, 0])].sort((a, b) => a - b)).toEqual([0, 1, 2, 3])
    expect([...inPlace([4, 0, 1, 2, 3])].sort((a, b) => a - b)).toEqual([1, 2, 3, 4])
    expect(inPlace([]).size).toBe(0)
    expect(inPlace([2, 1, 0]).size).toBe(1)
  })
})
