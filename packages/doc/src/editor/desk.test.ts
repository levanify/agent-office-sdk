import { describe, expect, it } from 'vitest'
import { deskOf, frameOnDesk, heldAt, pageAt, pageGap, pagesSeen, pointOnPage, scrollForHeld, scrollToShow, type Desk } from './desk.ts'

const a4 = { width: 595, height: 842 }, wide = { width: 842, height: 595 }
const at = (y: number, more: { readonly zoom?: number; readonly width?: number; readonly sizes?: readonly typeof a4[] } = {}): Desk => deskOf({ sizes: more.sizes ?? [a4, wide, a4], zoom: more.zoom ?? 1, room: { x: 0, y, width: more.width ?? 1200, height: 700 }, sharpness: 2 })

describe('pages on the desk', () => {
  it('W08 puts pages of different sizes below each other in the middle, with the same gap', () => {
    const desk = at(0), [first, second, third] = desk.pages
    expect((first?.left ?? 0) * 2 + (first?.width ?? 0)).toBeCloseTo(desk.wide, 0)
    expect((second?.left ?? 0) * 2 + (second?.width ?? 0)).toBeCloseTo(desk.wide, 0)
    expect((second?.top ?? 0) - (first?.top ?? 0) - (first?.height ?? 0)).toBeCloseTo(pageGap, 0)
    expect(desk.high).toBeGreaterThan((third?.top ?? 0) + (third?.height ?? 0))
  })
  it('W08 draws only the pages that are seen, also in the middle of 200', () => {
    const desk = at(120_000, { sizes: Array.from({ length: 200 }, () => a4) })
    expect(pagesSeen(desk).length).toBeLessThanOrEqual(2)
    expect(pagesSeen(desk)[0]?.index).toBe(pageAt(desk, 120_000))
  })
  it('W08 finds the same point again after a trip to the screen and back, at every zoom', () => {
    for (const zoom of [0.25, 0.73, 1, 2.6]) {
      const desk = at(900, { zoom }), frame = frameOnDesk(desk, 1, { x: 100, y: 50, width: 0, height: 0 })
      const back = pointOnPage(desk, { x: (frame?.x ?? 0) - desk.x, y: (frame?.y ?? 0) - desk.y })
      expect(back?.page).toBe(1)
      expect(back?.x).toBeCloseTo(100, 5)
      expect(back?.y).toBeCloseTo(50, 5)
    }
  })
  it('W08 keeps what is under the pointer in its place when the zoom changes', () => {
    const before = at(1500), held = heldAt(before, { x: 600, y: 300 })
    if (held === undefined) throw new Error('A point on the desk belongs to a page')
    const after = at(0, { zoom: 1.7 }), scroll = scrollForHeld(after, held), now = pointOnPage({ ...after, ...scroll }, { x: 600, y: 300 })
    expect(now?.page).toBe(held.page)
    expect(now?.y).toBeCloseTo(held.y, 3)
  })
  it('W08 scrolls only as far as is needed to show the caret, and not at all when it is seen', () => {
    const desk = at(0)
    expect(scrollToShow(desk, { x: 500, y: 200, width: 1, height: 20 })).toBeUndefined()
    expect(scrollToShow(desk, { x: 500, y: 690, width: 1, height: 20 })?.y).toBeCloseTo(690 + 20 + 28 - 700, 5)
  })
})
