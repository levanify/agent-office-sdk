import { describe, expect, it } from 'vitest'
import { besideWords } from './link-place.ts'

const room = { width: 900, height: 600 }
describe('the card about a linked number', () => {
  it('W13 stands below the words, and above them where there is no room', () => {
    expect(besideWords({ x: 200, top: 100, bottom: 116 }, room)).toEqual({ x: 200, y: 124 })
    expect(besideWords({ x: 200, top: 560, bottom: 576 }, room).y).toBeLessThan(560 - 100)
  })
  it('W13 stays inside the window', () => {
    expect(besideWords({ x: 880, top: 100, bottom: 116 }, room).x).toBeLessThanOrEqual(900 - 320)
    expect(besideWords({ x: 0, top: 10, bottom: 26 }, { width: 340, height: 100 })).toEqual({ x: 20 + 2, y: 8 })
  })
})
