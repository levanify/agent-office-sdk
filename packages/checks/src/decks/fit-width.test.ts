import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { loadFonts, type FontBook } from '@office/draw'
import { fitsNoMore, read, readDeck, saveSnapshot } from '@office/deck'
import { beforeAll, it, expect } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, TryDeck } from './try-deck.ts'
let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
})
const target = 'Slide 1/Label'
const base = () => {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addShape',
      kind: 'rect',
      name: 'Label',
      slide: 'Slide 1',
      text: 'WIDELY SPACED LETTERS',
      textStyle: { size: 18 },
      position: { x: 50, y: 110, width: 120, height: 200 },
      look: { textBox: { fit: 'none', wrap: true } },
    },
  )
  return file
}
const unwrap = { edit: 'setShapeStyle', shapes: [target], look: { textBox: { wrap: false } } }
it('D08 warns once when disabling wrapping makes text extend past the sides [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = base()
  const change = file.does(unwrap)
  expect(fitsNoMore(file.deck, change, fonts)).toEqual([{ place: target, error: 'Text does not fit its width' }])
  const move = file.does({ edit: 'setPosition', shapes: [target], moveX: 3 })
  expect(fitsNoMore(file.deck, move, fonts)).toEqual([])
})
it('D08 identifies only the part outside an imported horizontal clip [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = base()
  file.does(unwrap)
  const bytes = changedFile(asFile(file.deck), (path, xml) =>
    path === file.deck.slides[0]?.path ? xml.replace('<a:bodyPr', '<a:bodyPr horzOverflow="clip"') : xml,
  )
  const opened = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const answer = read(
    opened.deck,
    { what: 'object', role: 'viewer', place: 'Text fit of ' + target, after: undefined, limit: 30 },
    fonts,
  )
  if (isRefusal(answer)) throw Error(answer.message)
  const item = Schema.Struct({ clipped: Schema.Boolean, overflow: Schema.Array(Schema.String) })
  const ranges = answer.objects?.map((o) => Schema.decodeUnknownSync(item)(JSON.parse(o.text))) ?? []
  expect(ranges.some((x) => !x.clipped && x.overflow.length === 0)).toBe(true)
  expect(ranges.some((x) => x.clipped && x.overflow.includes('width'))).toBe(true)
})
