import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { loadFonts } from '../fonts/font-book.ts'
import type { Glyph, Instruction } from '../model/drawing.ts'
import { RunPaths } from './run-paths.ts'

function outline() {
  const points: number[][] = []
  const add = (...values: number[]) => {
    points.push(values)
  }
  return { points, moveTo: add, lineTo: add, quadraticCurveTo: add, bezierCurveTo: add, closePath: add }
}

it('R03 preserves internal glyph spacing and reuses only current text geometry while scrolling [cap:GATE-530]', async () => {
  const fonts = await loadFonts(
    (file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)),
    ['Liberation Sans'],
  )
  const font = { family: 'Liberation Sans', bold: false, italic: false }
  const id = fonts.face(font).glyphOf(65)
  const first: Glyph = { id, x: 10, y: 40, advance: 12, from: 0 }
  const text = (x: number, y: number): Extract<Instruction, { readonly kind: 'glyphs' }> => ({
    kind: 'glyphs',
    colour: '#000000',
    size: 12,
    font,
    text: 'AAA',
    glyphs: [first, { ...first, x, y, from: 1 }, { ...first, x: 34, from: 2 }],
  })
  const make = () => new RunPaths(outline, fonts)
  const paths = make()
  const original = text(22, 40)
  const before = paths.run(original, first)
  expect(before.points.length).toBeGreaterThan(0)
  expect(paths.run(original, first) === before).toBe(true)
  for (const changed of [text(23, 40), text(22, 38)]) {
    const fresh = make().run(changed, first)
    expect(fresh.points).not.toEqual(before.points)
    const revisited = paths.run(changed, first)
    expect(revisited === before).toBe(false)
    expect(revisited.points).toEqual(fresh.points)
    expect(paths.run(original, first) === before).toBe(true)
  }
  for (let i = 0; i < 24_000; i++) paths.run(text(21 + i / 24000, 40), first)
  const again = paths.run(original, first)
  expect(again === before).toBe(false)
  expect(again.points).toEqual(before.points)
})
