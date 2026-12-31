import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, textFits, writeDeck } from '@office/deck'
import { loadFonts, type FontBook } from '@office/draw'
import { at, checkPackage, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
})
const target = 'Slide 1/Title 1'
const text = 'Top\nMiddle\nLast'
const readFit = (file: TryDeck, limit = 80, after?: string) =>
  read(file.deck, { role: 'viewer', what: 'object', place: 'Text fit of ' + target, after, limit }, fonts)
const line = Schema.Struct({
  from: Schema.Finite,
  to: Schema.Finite,
  text: Schema.String,
  size: Schema.Finite,
  rendered: Schema.Finite,
  line: Schema.Finite,
  overflow: Schema.Array(Schema.String),
  clipped: Schema.Boolean,
  fit: Schema.String,
  minFont: Schema.optional(Schema.Finite),
  height: Schema.Finite,
  scale: Schema.Finite,
})
function values(file: TryDeck, limit = 80, after?: string) {
  const result = readFit(file, limit, after)
  if (isRefusal(result)) throw Error(result.message)
  return {
    items: result.objects?.map((x) => Schema.decodeUnknownSync(line)(JSON.parse(x.text))) ?? [],
    next: result.next,
  }
}
const style = (fit: string, minFont?: number) => ({
  edit: 'setShapeStyle',
  shapes: [target],
  look: { textBox: { fit, anchor: 'top', ...(minFont === undefined ? {} : { minFont }) } },
})
const fixture = () => {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: text },
    { edit: 'setTextStyle', at: target, style: { size: 24 } },
    { edit: 'setPosition', shapes: [target], x: 80, y: 100, width: 220, height: 16 },
    style('none'),
  )
  return file
}
it('D08 clamps proportional shrink at the chosen point size and reports exact remaining title offsets [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = fixture()
  const original = file.save()
  const changed = file.tries(style('shrink', 12))
  expect(changed).not.toHaveProperty('refused')
  if (isRefusal(changed)) throw Error(changed.message)
  const first = values(file, 1)
  expect(first.next).toBe('1')
  expect(first.items).toMatchObject([
    {
      fit: 'shrink',
      minFont: 12,
      text: 'Top',
      from: 0,
      to: 3,
      line: 1,
      size: 24,
      rendered: 12,
      scale: 0.5,
      overflow: [],
    },
  ])
  const rest = values(file, 8, first.next)
  expect(rest.next).toBeUndefined()
  expect(rest.items).toMatchObject([
    { text: 'Middle', from: 4, to: 10, line: 2, rendered: 12, overflow: ['height'] },
    { text: 'Last', from: 11, to: 15, line: 3, rendered: 12, overflow: ['height'] },
  ])
  for (const copy of ['full', 'clean'] as const) {
    const bytes = writeDeck(file.deck, { copy, fits: textFits(file.deck, fonts) }).bytes
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    const returned = new TryDeck(saveSnapshot(readDeck(bytes).deck))
    expect(at(returned.shapes(1)[0]?.element, 'p:txBody', 'a:bodyPr', 'a:normAutofit')?.attributes['fontScale']).toBe(
      '50000',
    )
    expect(values(returned).items.map((x) => [x.text, x.rendered, x.minFont])).toEqual(
      ['Top', 'Middle', 'Last'].map((t) => [t, 12, copy === 'clean' ? undefined : 12]),
    )
  }
  file.shared.takeBack(changed)
  expect(file.save()).toEqual(original)
})
it('D08 distinguishes imported clipping from ordinary overflow and expands to fit when asked [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = fixture()
  const result = readFit(file)
  expect(result).not.toHaveProperty('refused')
  expect(values(file).items.at(-1)).toMatchObject({
    text: 'Last',
    fit: 'none',
    rendered: 24,
    overflow: ['height'],
    clipped: false,
  })
  const bytes = changedFile(asFile(file.deck), (path, xml) =>
    path === file.deck.slides[0]?.path ? xml.replace('<a:bodyPr', '<a:bodyPr vertOverflow="clip"') : xml,
  )
  const opened = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  expect(values(opened).items.at(-1)).toMatchObject({ text: 'Last', overflow: ['height'], clipped: true })
  opened.does(style('grow'))
  const grown = values(opened).items
  expect(grown[0]?.height).toBeGreaterThan(60)
  expect(grown.map((x) => [x.fit, x.overflow, x.clipped])).toEqual(Array.from({ length: 3 }, () => ['grow', [], false]))
})
it('D08 reports the exact overhanging suffix of a new unwrapped shape with real font advances [cap:SL-17] [cap:CMD-DECK-ADD-SHAPE]', () => {
  const file = new TryDeck()
  const raw = 'MMMMMMMMMMMMMMMM'
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  const change = file.tries({
    edit: 'addShape',
    slide: 'Slide 1',
    kind: 'rect',
    name: 'Title 1',
    text: raw,
    position: { x: 80, y: 100, width: 76, height: 80 },
    look: { textBox: { fit: 'shrink', minFont: 12, wrap: false } },
    textStyle: { size: 24 },
    paragraphStyle: { align: 'left' },
  })
  expect(change).not.toHaveProperty('refused')
  const [inside, over] = values(file).items
  expect(inside).toMatchObject({ from: 0, rendered: 12, overflow: [] })
  expect(over).toMatchObject({ to: raw.length, rendered: 12, overflow: ['width'] })
  expect(over?.from).toBe(inside?.to)
  expect(inside?.text).toBe(raw.slice(0, inside?.to))
  expect(over?.text).toBe(raw.slice(over?.from))
})
