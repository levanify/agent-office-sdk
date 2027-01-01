import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, writeDeck } from '@office/deck'
import { at, checkPackage, child, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, TryDeck } from './try-deck.ts'
const address = 'Slide 1/Direction'
const text = 'Budget 29 שלום'
const create = {
  edit: 'addShape',
  slide: 'Slide 1',
  name: 'Direction',
  kind: 'rect',
  text,
  position: { x: 100, y: 80, width: 220, height: 260, rotation: 21 },
  paragraphStyle: { rightToLeft: true },
  textStyle: { bold: true },
}
function fixture() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
const input = (writingMode: string) => ({
  edit: 'setShapeStyle',
  shapes: [address],
  look: { textBox: { writingMode } },
})
const shape = (file: TryDeck) => file.shapes(1)[0]?.element
const body = (file: TryDeck) => child(shape(file), 'p:txBody')
const flow = (file: TryDeck) => child(body(file), 'a:bodyPr')?.attributes['vert']
function inspect(file: TryDeck) {
  const result = read(file.deck, {
    role: 'viewer',
    what: 'object',
    place: 'Text format of ' + address,
    after: undefined,
    limit: 1,
  })
  if (isRefusal(result)) throw Error(result.message)
  return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
    JSON.parse(result.objects?.[0]?.text ?? 'null'),
  )
}
it('D08 creates a rotated text box with clockwise writing and independently toggles paragraph direction [cap:SL-16] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-PARAGRAPH-STYLE]', () => {
  const file = fixture()
  const made = file.tries({ ...create, look: { textBox: { writingMode: 'vertical' } } })
  expect(made).not.toHaveProperty('refused')
  expect(flow(file)).toBe('vert')
  expect(inspect(file)).toMatchObject({ text, display: { writingMode: 'vertical', rightToLeft: true } })
  const changed = file.does({ edit: 'setParagraphStyle', at: address, style: { rightToLeft: false } })
  expect(flow(file)).toBe('vert')
  expect(inspect(file)).toMatchObject({ text, display: { writingMode: 'vertical', rightToLeft: false } })
  file.shared.takeBack(changed)
  expect(inspect(file)).toMatchObject({ display: { rightToLeft: true } })
})
it('D08 writes both vertical directions and returns to horizontal without changing mixed-direction runs or placement [cap:SL-16] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = fixture()
  file.does(create)
  const original = file.save()
  const initial = child(shape(file), 'p:spPr'),
    paragraph = child(body(file), 'a:p')
  for (const [mode, vert] of [
    ['vertical', 'vert'],
    ['vertical270', 'vert270'],
    ['horizontal', 'horz'],
  ] as const) {
    const move = file.tries(input(mode))
    expect(move).not.toHaveProperty('refused')
    if (isRefusal(move)) throw Error(move.message)
    expect(child(shape(file), 'p:spPr')).toEqual(initial)
    expect(child(body(file), 'a:p')).toEqual(paragraph)
    expect(flow(file)).toBe(vert)
    for (const copy of ['full', 'clean'] as const) {
      const bytes = writeDeck(file.deck, { copy }).bytes
      expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
      const returned = new TryDeck(saveSnapshot(readDeck(bytes).deck))
      expect(textOf(body(returned))).toBe(text)
      expect(flow(returned)).toBe(vert)
      expect(at(shape(returned), 'p:spPr', 'a:xfrm')?.attributes['rot']).toBe('1260000')
      expect(inspect(returned)).toMatchObject({
        text,
        style: { bold: true },
        display: { writingMode: mode, rightToLeft: true },
      })
    }
    file.shared.takeBack(move)
    expect(file.save()).toEqual(original)
  }
})
it('D07 distinguishes upright imported writing and preserves it across unrelated style changes [cap:SL-16] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const made = fixture()
  made.does(create)
  const bytes = changedFile(asFile(made.deck), (path, xml) =>
    path === made.deck.slides[0]?.path ? xml.replace('<a:bodyPr', '<a:bodyPr vert="eaVert"') : xml,
  )
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  expect(flow(file)).toBe('eaVert')
  expect(inspect(file)).toMatchObject({ display: { writingMode: 'stacked' } })
  file.does({ edit: 'setShapeStyle', shapes: [address], look: { textBox: { wrap: false } } })
  expect(flow(file)).toBe('eaVert')
  const before = file.save()
  expect(file.tries(input('diagonal'))).toMatchObject({ refused: 'invalid' })
  expect(
    file.tries(input('vertical'), {
      edit: 'setShapeStyle',
      shapes: ['Slide 1/Missing'],
      look: { textBox: { writingMode: 'horizontal' } },
    }),
  ).toMatchObject({ refused: 'invalid' })
  expect(file.save()).toEqual(before)
})
