import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { loadFonts } from '../fonts/font-book.ts'
import { drawLine } from './draw-line.ts'
import { layParagraph, placeItems, type LaidParagraph } from './lay-paragraph.ts'
import { plainParagraph } from './paragraph.ts'

const fonts = await loadFonts((file) => readFile(new URL('../../fonts/' + file, import.meta.url)))
function layout(text: string, width = 200) {
  const run = { text, font: { family: 'Arial', bold: false, italic: false }, size: 12, colour: '#000000' }
  return layParagraph(plainParagraph([run]), width, fonts)
}
const ink = (laid: LaidParagraph) =>
  laid.lines.map((line) =>
    drawLine(laid, line, 0, 0)
      .flatMap((i) => (i.kind === 'glyphs' ? [i.text] : []))
      .join(''),
  )
function width(text: string) {
  const line = layout(text).lines[0]
  if (!line) throw Error('Expected a reference line')
  return line.width
}
it('D01 hides authored soft hyphens until the measured break fits at the end of a line [cap:DO-26]', () => {
  const text = 'alpha\u00ADbeta'
  const wide = layout(text)
  expect(wide.shaped.text).toBe(text)
  expect(ink(wide)).toEqual(['alphabeta'])
  expect(wide.lines[0]?.width).toBeCloseTo(width('alphabeta'), 5)
  const room = width('alpha-')
  const narrow = layout(text, room)
  expect(ink(narrow)).toEqual(['alpha-', 'beta'])
  expect(narrow.lines.map((line) => [line.from, line.to])).toEqual([
    [0, 6],
    [6, 10],
  ])
  const first = narrow.lines[0]
  if (!first) throw Error('Missing first line')
  expect(first.width).toBeCloseTo(room, 5)
  expect(placeItems(narrow, first).reduce((sum, p) => sum + p.width, 0)).toBeCloseTo(room, 5)
  const smaller = layout(text, room - 0.2)
  expect(smaller.lines.every((line) => line.width <= room - 0.199)).toBe(true)
  expect(ink(smaller).join('').replaceAll('-', '')).toBe('alphabeta')
  expect(ink(layout('\u00ADalpha\u00AD beta\u00AD'))).toEqual(['alpha beta'])
  expect(ink(layout('alpha-beta'))).toEqual(['alpha-beta'])
})
