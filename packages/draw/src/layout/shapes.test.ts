import { describe, expect, it } from 'vitest'
import { withHeads } from './arrow-heads.ts'
import { dashLengths, linearPaint, patternFill, shadowBehind } from './fills.ts'
import { arcFrom, shapePath } from './shape-path.ts'
import { shapes } from './shapes.data.ts'

const numbersIn = (path: string): readonly number[] => (path.match(/-?[\d.]+/g) ?? []).map(Number)
describe('preset shapes', () => {
  it('D04 draws every preset in the standard, at any size, with numbers only', () => {
    for (const name of shapes.keys()) for (const [width, height] of [[100, 60], [0, 40], [1, 900]] as const) {
      const shape = shapePath(name, width, height)
      expect(shape?.paths.every((p) => p.path.startsWith('M') && numbersIn(p.path).every(Number.isFinite)), `${name} ${width} x ${height}`).toBe(true)
    }
    expect([shapes.size, shapePath('notAShape', 1, 1)]).toEqual([187, undefined])
  })
  it('D04 moves a corner with its adjustment, and keeps it within the shape', () => {
    const path = (adj: number): string | undefined => shapePath('round1Rect', 100, 50, { adj })?.paths[0]?.path
    expect(path(50_000)).toBe('M0 0L75 0C88.807 0 100 11.193 100 25L100 50L0 50Z')
    expect(path(90_000)).toBe(path(50_000))
  })
  it('D04 reads an angle on an ellipse as a person sees it, not as the circle behind it', () => {
    const pie = shapePath('pie', 200, 100, { adj1: 0, adj2: 45 * 60_000 }), [line = ''] = pie?.paths.map((p) => p.path) ?? [], ends = numbersIn(line), x = (ends.at(-4) ?? 0) - 100, y = (ends.at(-3) ?? 0) - 50
    expect(y / x).toBeCloseTo(1, 3)
    expect(x * x / 10_000 + y * y / 2500).toBeCloseTo(1, 3)
  })
  it('D04 goes round a whole circle, forwards and backwards, and ends where it began', () => {
    for (const [from, sweep] of [[180, 360], [-90, -360], [270, 359.999], [30, 720]] as const) {
      const arc = arcFrom(10, 10, 40, 20, from, sweep)
      expect(arc.x).toBeCloseTo(10, 1)
      expect(arc.y).toBeCloseTo(10, 1)
    }
  })
  it('D04 gives the place for text, for connectors and for the handles', () => {
    const shape = shapePath('ellipse', 100, 100), rounded = shapePath('roundRect', 100, 40)
    expect(shape?.textFrame.x).toBeCloseTo(14.645, 2)
    expect(shape?.connections).toHaveLength(8)
    expect(rounded?.handles).toEqual([{ kind: 'xy', x: 6.6668, y: 0, first: { adjustment: 'adj', least: 0, most: 50_000 }, second: undefined }])
  })
})
describe('lines, fills and shadows', () => {
  it('D04 shortens a line under its arrow head, so that the line does not stick out of the tip', () => {
    const { path, heads } = withHeads('M0 0L100 0', 2, undefined, { kind: 'triangle', width: 'med', length: 'med' })
    expect(heads).toEqual([{ path: 'M100 0L94 3L94 -3Z', filled: true }])
    expect(path).toBe('M0 0L94.6 0')
    expect(withHeads('M0 0L10 0L10 10Z', 2, undefined, { kind: 'triangle', width: 'med', length: 'med' }).heads).toEqual([])
  })
  it('D04 points a head at the end of a curve in the direction of the curve', () => {
    const { heads } = withHeads('M0 0C50 0 100 50 100 100', 2, { kind: 'oval', width: 'sm', length: 'sm' }, { kind: 'stealth', width: 'lg', length: 'lg' })
    expect(heads.map((h) => h.path.slice(0, 22))).toEqual(['M100 100L95 90L100 94L', 'M2 0C2 -1.105 1.105 -2'])
  })
  it('D04 runs a gradient from corner to corner at the angle that is asked', () => {
    const stops = [{ at: 1, colour: '#000000' }, { at: 0, colour: '#FFFFFF' }], frame = { x: 0, y: 0, width: 200, height: 100 }
    expect(linearPaint(frame, 90, stops, false)).toMatchObject({ from: [100, 0], to: [100, 100], stops: [{ at: 0 }, { at: 1 }] })
    expect(linearPaint(frame, 0, stops, true)).toMatchObject({ from: [0, 50], to: [200, 50] })
  })
  it('D04 keeps dots of a pattern inside the shape, and gives a large shape one mixed colour', () => {
    const small = patternFill('ltHorz', 'M0 0L6 0L6 6Z', { x: 0, y: 0, width: 6, height: 6 }, { fore: '#FF0000', back: '#FFFFFF' }), large = patternFill('pct50', 'M0 0Z', { x: 0, y: 0, width: 900, height: 700 }, { fore: '#FF0000', back: undefined })
    expect(small[1]).toMatchObject({ kind: 'clip', path: 'M0 0L6 0L6 6Z', inside: [{ path: 'M0 0h6v0.75h-6ZM0 3h6v0.75h-6Z' }] })
    expect(large).toMatchObject([{ kind: 'path', fill: { opacity: 0.5 } }])
  })
  it('D04 adds the steps of a soft shadow up to the darkness that is asked', () => {
    const [group] = shadowBehind([{ path: 'M0 0Z', filled: true, line: 0 }], { blur: 4, distance: 10, angle: 90, colour: '#000000', opacity: 0.4 }), inside = group?.kind === 'group' ? group.inside : []
    const seen = inside.reduce((clear, i) => clear * (1 - (i.kind === 'path' && i.fill?.kind === 'solid' ? i.fill.opacity ?? 1 : 0)), 1)
    expect(1 - seen).toBeCloseTo(0.4, 6)
    expect(dashLengths('lgDash', 2)).toEqual([16, 6])
  })
})
