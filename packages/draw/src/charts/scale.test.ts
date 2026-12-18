import { describe, expect, it } from 'vitest'
import { numberScale, type Content, type Scale } from './scale.ts'

type Wanted = Parameters<typeof numberScale>[0]
const automatic: Wanted = { backwards: false }
const scaleOf = (least: number, most: number, room: number, wanted: Partial<Wanted> = {}, content: Partial<Content> = {}): Scale => numberScale({ ...automatic, ...wanted }, { extent: { least, most }, percent: false, apart: false, ...content }, () => room)
const said = ({ least, most, every }: Scale): readonly number[] => [least, most, every]

describe('the scale of an axis', () => {
  it('H14 chooses the limits and the step that Excel and PowerPoint saved in their own pictures of charts', () => {
    const apart = { apart: true }, saved: readonly (readonly [Scale, readonly [number, number, number]])[] = [
      [scaleOf(0, 454, 11), [0, 500, 50]], [scaleOf(0, 90, 9), [0, 100, 20]], [scaleOf(16, 2_250, 6), [0, 2_500, 500]], [scaleOf(0, 167_441, 8), [0, 200_000, 50_000]], [scaleOf(0, 107, 8), [0, 120, 20]],
      [scaleOf(0.3, 22.4, 6), [0, 25, 5]], [scaleOf(1, 91, 12), [0, 100, 10]], [scaleOf(0, 0.34, 8), [0, 0.4, 0.05]], [scaleOf(0, 60, 10), [0, 70, 10]],
      [scaleOf(2.5, 3, 10, {}, apart), [2.4, 3.1, 0.1]], [scaleOf(2.499, 3, 10, {}, apart), [0, 3.5, 0.5]], [scaleOf(1, 3, 10, {}, apart), [0, 3.5, 0.5]], [scaleOf(1, 3, 10, { every: 1 }, apart), [0, 4, 1]], [scaleOf(1, 3, 10, { every: 0.25 }, apart), [0, 3.25, 0.25]],
      [scaleOf(1, 3, 10, { every: 0.1 }, apart), [0, 3.2, 0.1]], [scaleOf(1, 3, 10, { every: 0.1, least: 2 }, apart), [2, 3.1, 0.1]], [scaleOf(10.53, 11.29, 8, { least: 0 }), [0, 12, 2]],
    ]
    for (const [scale, wanted] of saved) expect(said(scale)).toEqual(wanted)
  })
  it('H14 starts a line above zero only where its numbers lie close together, and does the same below zero', () => {
    expect(said(scaleOf(90, 100, 10))).toEqual([84, 102, 2])
    expect(said(scaleOf(-100, -90, 10))).toEqual([-102, -84, 2])
    expect(said(scaleOf(5, 5, 10))).toEqual([0, 6, 1])
    expect(said(scaleOf(0, 0, 10))).toEqual([0, 1, 0.1])
    expect(said(scaleOf(-40, 60, 10))).toEqual([-60, 80, 20])
  })
  it('H06 always finds a step, however little room there is and whatever the numbers are', () => {
    for (const [least, most] of [[-1, 2], [-1e308, 1.7e308], [0, 5e-324], [1e15, 1e15 + 1], [-1e-12, 1e12], [0.1 + 0.2, 0.3]] as const) for (const room of [0.1, 1, 2, 5, 40]) {
      const { least: low, most: high, ticks, place } = scaleOf(least, most, room)
      expect(low <= least && high >= most && ticks.length > 0 && ticks.length < 12, `${least} to ${most} in ${room}`).toBe(true)
      expect([place(least), place(most)].every((at) => at >= -1e-9 && at <= 1 + 1e-9)).toBe(true)
    }
    expect(scaleOf(-1, 2, 1).ticks).toEqual([-5, 0, 5])
  })
  it('H06 keeps limits that were asked for, and finds the others beside them', () => {
    expect(said(scaleOf(3, 9, 10, { most: 0.5 }))).toEqual([0, 0.5, 0.05])
    expect(said(scaleOf(10, 50, 10, { least: 100 }))).toEqual([100, 105, 0.5])
    expect(scaleOf(0, 100, 10, { every: 1e-9 }).ticks.length).toBeLessThan(12)
  })
  it('H06 begins a log axis at one, or at the power below the smallest number', () => {
    const log = { log: 10 }
    expect(said(scaleOf(54.9, 2_011, 8, log)).slice(0, 2)).toEqual([1, 10_000])
    expect(said(scaleOf(8, 12, 8, log)).slice(0, 2)).toEqual([1, 100])
    expect(said(scaleOf(0.02, 5, 8, log)).slice(0, 2)).toEqual([0.01, 10])
    expect(said(scaleOf(100, 130, 8, { ...log, most: 100 })).slice(0, 2)).toEqual([1, 100])
    expect(scaleOf(8, 80, 8, { ...log, least: 8, most: 80 }).ticks).toEqual([8, 80])
    expect(scaleOf(1, 1e6, 8, { ...log, every: 100 }).ticks).toEqual([1, 100, 10_000, 1_000_000])
    expect(scaleOf(1, 10, 8, log).minor).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10])
  })
})
