import { describe, expect, it } from 'vitest'
import { edgeAt, gripsOf, reshaped } from './reshaping.ts'

const frame = { x: 100, y: 50, width: 200, height: 100 }
describe('a drawing pulled by the mouse', () => {
  it('S28 moves, and stops at the top and the left of the sheet', () => {
    expect(reshaped(frame, { edge: { x: 0, y: 0 }, keep: false, x: 10, y: -80 })).toEqual({ ...frame, x: 110, y: 0 })
  })
  it('S28 keeps the opposite edge where it is when an edge or a corner is pulled', () => {
    expect(reshaped(frame, { edge: { x: -1, y: -1 }, keep: false, x: 20, y: 10 })).toEqual({ x: 120, y: 60, width: 180, height: 90 })
    expect(reshaped(frame, { edge: { x: 1, y: 0 }, keep: false, x: 30, y: 99 })).toEqual({ ...frame, width: 230 })
    expect(reshaped(frame, { edge: { x: -1, y: 0 }, keep: false, x: -500, y: 0 })).toEqual({ ...frame, x: 0, width: 300 })
    expect(reshaped(frame, { edge: { x: 1, y: 1 }, keep: false, x: -900, y: -900 })).toEqual({ ...frame, width: 12, height: 12 })
  })
  it('S28 keeps the proportion of a corner with Shift, inside the sheet', () => {
    expect(reshaped(frame, { edge: { x: 1, y: 1 }, keep: true, x: 100, y: 0 })).toEqual({ ...frame, width: 300, height: 150 })
    const { width, height, x, y } = reshaped(frame, { edge: { x: -1, y: -1 }, keep: true, x: -900, y: 0 })
    expect(width / height).toBeCloseTo(2)
    expect([x, y]).toEqual([0, 0])
  })
  it('S28 has eight places to pull, and only corners on a small drawing', () => {
    expect(gripsOf(frame)).toHaveLength(8)
    expect(gripsOf({ ...frame, width: 20, height: 20 })).toHaveLength(4)
    expect(edgeAt(frame, 301, 99, 6)).toEqual({ x: 1, y: 0 })
    expect(edgeAt(frame, 200, 100, 6)).toBeUndefined()
  })
})
