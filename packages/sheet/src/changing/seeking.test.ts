import { describe, expect, it } from 'vitest'
import { seekZero, type Goal } from './seeking.ts'

const goal: Goal = { start: 1, from: Number.NEGATIVE_INFINITY, to: Number.POSITIVE_INFINITY, close: 1e-9, most: 200 }
const value = (rate: number): number => [-1000, 300, 400, 500, 200].reduce((sum, flow, i) => sum + flow / (1 + rate) ** i, 0)
describe('seeking an input', () => {
  it('S21 finds straight lines, curves and steep answers', () => {
    expect(seekZero((x) => 3 * x - 12, goal)).toMatchObject({ found: true })
    expect(seekZero((x) => 3 * x - 12, goal).input).toBeCloseTo(4, 9)
    expect(seekZero((x) => x * x - 2, goal).input).toBeCloseTo(Math.SQRT2, 8)
    expect(value(seekZero(value, { ...goal, start: 0.1, from: -0.9 }).input)).toBeCloseTo(0, 8)
    expect(seekZero((x) => Math.exp(x) - 1e6, goal).input).toBeCloseTo(13.815510557964, 6)
    expect(seekZero((x) => (x < 50 ? -1 : x - 49.5), { ...goal, close: 0.6 })).toMatchObject({ found: true })
  })
  it('S21 starts from an empty input, passes places without a number, and stays inside its limits', () => {
    expect(seekZero((x) => (x <= 0 ? undefined : Math.log(x) - 2), { ...goal, start: 0 }).input).toBeCloseTo(7.38905609893065, 6)
    const tried: number[] = []
    expect(seekZero((x) => { tried.push(x); return x - 20 }, { ...goal, from: 0, to: 10 })).toMatchObject({ found: false, input: 10, gap: -10 })
    expect(tried.every((x) => x >= 0 && x <= 10)).toBe(true)
  })
  it('S21 says how close it came when there is no answer', () => {
    const none = seekZero((x) => x * x + 1, goal)
    expect(none.found).toBe(false)
    expect(none.gap).toBeGreaterThanOrEqual(1)
    expect(none.tries).toBeLessThanOrEqual(200)
  })
})
