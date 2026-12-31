import { isRefusal } from '@office/core'
import { readFile } from 'node:fs/promises'
import { read, readDeck, saveSnapshot, writeDeck, textFits } from '@office/deck'
import { loadFonts } from '@office/draw'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { TryDeck } from './try-deck.ts'

const target = 'Slide 1/Body'
const text = 'Text 25 שלום'
const create = {
  edit: 'addShape',
  slide: 'Slide 1',
  name: 'Body',
  kind: 'rect',
  text,
  position: { x: 70, y: 80, width: 140, height: 40 },
  textStyle: { size: 24 },
}
const style = (fit: string, minFont: number) => ({
  edit: 'setShapeStyle',
  shapes: [target],
  look: { textBox: { fit, minFont, writingMode: 'vertical', wrap: false } },
})
const range = Schema.Struct({
  text: Schema.String,
  from: Schema.Finite,
  to: Schema.Finite,
  rendered: Schema.Finite,
  minFont: Schema.Finite,
  overflow: Schema.Array(Schema.String),
})

it('D08 refuses nonfinite, out-of-range and incompatible minimum sizes atomically [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE] [cap:CMD-DECK-ADD-SHAPE]', () => {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  const before = file.save()
  for (const request of [
    ...[0, 0.9, 4001, NaN, Infinity, -Infinity].map((n) => style('shrink', n)),
    style('none', 16),
    style('grow', 16),
  ]) {
    expect(file.tries({ ...create, look: request.look })).toMatchObject({ refused: 'invalid' })
    expect(file.tries(create, request)).toMatchObject({ refused: 'invalid' })
    expect(file.save()).toEqual(before)
  }
})
it('D08 keeps the fractional floor and mixed-direction offsets across snapshot and full vertical saves [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' }, create, style('shrink', 12.5))
  const bytes = writeDeck(file.deck, { copy: 'full', fits: textFits(file.deck, fonts) }).bytes
  for (const copy of [file, new TryDeck(file.save()), new TryDeck(saveSnapshot(readDeck(bytes).deck))]) {
    const result = read(
      copy.deck,
      { role: 'viewer', what: 'object', place: 'Text fit of ' + target, after: undefined, limit: 16 },
      fonts,
    )
    if (isRefusal(result)) throw Error(result.message)
    const ranges = result.objects?.map((item) => Schema.decodeUnknownSync(range)(JSON.parse(item.text))) ?? []
    expect(ranges.map((item) => item.text).join('')).toBe(text)
    expect(ranges.some((item) => item.overflow.includes('height'))).toBe(true)
    for (const item of ranges) {
      expect(item.minFont).toBe(12.5)
      expect(item.rendered).toBeGreaterThanOrEqual(12.5)
      expect(item.rendered).toBeCloseTo(12.5, 3)
      expect(text.slice(item.from, item.to)).toBe(item.text)
    }
  }
})
