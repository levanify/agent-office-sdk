import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { read, textFits } from '@office/deck'
import { loadFonts, type FontBook } from '@office/draw'
import { beforeAll, expect, it } from 'vitest'
import { Schema } from 'effect'
import { TryDeck } from './try-deck.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
})
const target = 'Slide 1/Forecast'
const text = [
  { text: 'Forecast', style: { size: 32 } },
  { text: '2026', style: { size: 16 } },
]
const plain = {
  edit: 'addShape',
  slide: 'Slide 1',
  name: 'Forecast',
  kind: 'rect',
  text,
  position: { x: 40, y: 100, width: 260, height: 10 },
}
const look = { textBox: { fit: 'shrink', minFont: 12 } }
function empty() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
const range = Schema.Struct({ text: Schema.String, rendered: Schema.Finite, overflow: Schema.Array(Schema.String) })
function inspect(file: TryDeck) {
  const value = read(
    file.deck,
    { role: 'viewer', what: 'object', place: 'Text fit of ' + target, after: undefined, limit: 3 },
    fonts,
  )
  return isRefusal(value) ? value : value.objects?.map((x) => Schema.decodeUnknownSync(range)(JSON.parse(x.text)))
}
it('D08 sizes both runs relative to the smaller face during insertion [cap:SL-17] [cap:CMD-DECK-ADD-SHAPE]', () => {
  const file = empty()
  expect(file.tries({ ...plain, look })).not.toHaveProperty('refused')
  expect(textFits(file.deck, fonts)).toMatchObject([{ scale: { font: 0.75 } }])
  expect(inspect(file)).toEqual([
    { text: 'Forecast', rendered: 24, overflow: ['height'] },
    { text: '2026', rendered: 12, overflow: ['height'] },
  ])
})
it('D08 reports both overflowing sizes in a warning-only box before shrinking [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = empty()
  file.does(plain, { edit: 'setShapeStyle', shapes: [target], look: { textBox: { fit: 'none' } } })
  expect(inspect(file)).toEqual([
    { text: 'Forecast', rendered: 32, overflow: ['height'] },
    { text: '2026', rendered: 16, overflow: ['height'] },
  ])
})
it('D08 never enlarges a smaller existing run and clears the floor on return to warning mode [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = empty()
  file.does(plain)
  const change = { edit: 'setShapeStyle', shapes: [target], look: { textBox: { fit: 'shrink', minFont: 18 } } }
  expect(file.tries(change)).not.toHaveProperty('refused')
  expect(inspect(file)).toEqual([
    { text: 'Forecast', rendered: 32, overflow: ['height'] },
    { text: '2026', rendered: 16, overflow: ['height'] },
  ])
  file.does({ ...change, look: { textBox: { fit: 'none' } } }, { ...change, look: { textBox: { fit: 'shrink' } } })
  expect(textFits(file.deck, fonts)[0]?.scale.font).toBeLessThan(1)
})
