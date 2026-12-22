import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { loadFonts } from '../fonts/font-book.ts'
import { drawLine } from './draw-line.ts'
import { layParagraph, placeItems, type LaidParagraph } from './lay-paragraph.ts'
import { plainParagraph } from './paragraph.ts'

const fonts = await loadFonts((file) => readFile(new URL('../../fonts/' + file, import.meta.url)))
const style = { font: { family: 'Arial', bold: false, italic: false }, size: 12, colour: '#000000' }
function layout(text: string, width: number, exceptions: readonly string[] = [], zone = 0, language?: string) {
  const options = { hyphenation: { language: 'en-US' as const, exceptions, zone }, left: 0 }
  return layParagraph(plainParagraph([{ ...style, text, language }], options), width, fonts)
}
const visible = (laid: LaidParagraph) =>
  laid.lines.map((line) =>
    drawLine(laid, line, 0, 0)
      .flatMap((i) => (i.kind === 'glyphs' ? [i.text] : []))
      .join('')
      .trimEnd(),
  )
function measure(text: string) {
  const width = layout(text, 400).lines[0]?.width
  if (width === undefined) throw Error('Missing reference line')
  return width
}
it('D01 lays out English dictionary breaks without changing text, language or glyph positions [cap:DO-26]', () => {
  const room = measure('hyphen-')
  const laid = layout('hyphenation', room)
  expect(visible(laid)).toEqual(['hyphen-', 'ation'])
  expect(laid.shaped.text).toBe('hyphenation')
  const first = laid.lines[0]
  if (first === undefined) throw Error('No first line')
  expect(first.to).toBe(6)
  expect(first.width).toBeCloseTo(room, 4)
  expect(placeItems(laid, first).reduce((s, i) => s + i.width, 0)).toBeCloseTo(room, 4)
  const glyphs = drawLine(laid, first, 0, 0).flatMap((i) => (i.kind === 'glyphs' ? i.glyphs : []))
  expect(glyphs.at(-1)?.x).toBeCloseTo(measure('hyphen'), 4)
  expect(glyphs.reduce((sum, g) => sum + g.advance, 0)).toBeCloseTo(room, 4)
  expect(visible(layout('hyphenation', room - 0.1))[0]).toBe('hy-')
  expect(visible(layout('associate', measure('asso-')))[0]).toBe('asso-')
  expect(visible(layout('hyphenation', room, [], 0, 'fr-FR')).join('')).toBe('hyphenation')
  expect(visible(layout('hyphenation', room, ['HYPHENATION'])).join('')).toBe('hyphenation')
  expect(visible(layout('hyphenation', room, ['hyp-henation']))[0]).toBe('hyp-')
  const margin = measure('it hy-')
  expect(visible(layout('it hyphenation', margin))[0]).toBe('it hy-')
  expect(visible(layout('it hyphenation', margin, [], margin - measure('it')))[0]).toBe('it')
  expect(visible(layout('it hy\u00adphenation', margin, [], margin))[0]).toBe('it hy-')
})
