import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { loadFonts } from '../fonts/font-book.ts'
import { caretAt, placeAt, selectionFrames } from './caret.ts'
import { layoutText } from './lay-text.ts'
import { plainParagraph } from './paragraph.ts'

it('D08 projects insertion, hit testing and the whole selection onto a curved first line without moving flat text [cap:SL-18]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL('../../fonts/' + file, import.meta.url)))
  const line = plainParagraph([
    { text: 'Market', font: { family: 'Arial', bold: false, italic: false }, colour: '#000000', size: 12 },
  ])
  const ordinary = layoutText(
    [line, line],
    { frame: { x: 8, y: 12, width: 130, height: 100 }, wrap: true, anchor: 'top' },
    fonts,
  )
  const baseline = (x: number) => 20 + x / 2
  const warped = { ...ordinary, baseline }
  const start = { paragraph: 0, at: 0 },
    point = { paragraph: 0, at: 2 },
    end = { paragraph: 0, at: 6 }
  const original = caretAt(ordinary, point)
  if (!original) throw Error('Missing insertion point')
  const y = original.top + baseline(original.x)
  expect(placeAt(ordinary, original.x, original.top + original.height / 2)).toEqual(point)
  expect(placeAt(ordinary, original.x, y + original.height / 2).paragraph).toBe(1)
  expect(caretAt(warped, point)?.top).toBeCloseTo(y, 5)
  expect(placeAt(warped, original.x, y + original.height / 2)).toEqual(point)
  const plain = selectionFrames(ordinary, start, end),
    selected = selectionFrames(warped, start, end)
  expect(plain).toHaveLength(1)
  expect(selected.length).toBeGreaterThan(1)
  const first = plain[0]
  if (!first) throw Error('Missing selection')
  expect(selected.reduce((n, item) => n + item.width, 0)).toBeCloseTo(first.width, 5)
  for (const item of selected) expect(item.y).toBeCloseTo(first.y + baseline(item.x + item.width / 2), 5)
  expect(caretAt(ordinary, point)).toEqual(original)
})
