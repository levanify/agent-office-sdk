import { isRefusal } from '@office/core'
import { read, readDeck, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, reopened, TryDeck } from './try-deck.ts'

const slide = 'Slide 1',
  place = slide + '/Remarks'
const strokes = [
  [
    { x: 0.25, y: 0.75 },
    { x: 0.5, y: 0.25 },
    { x: 0.75, y: 0.75 },
  ],
  [
    { x: 0.75, y: 0.5 },
    { x: 0.25, y: 0.5 },
  ],
]
const mark = { edit: 'addInk', slide, strokes, name: 'Remarks' }
function setup() {
  const deck = new TryDeck()
  deck.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return deck
}
function inspect(deck: DeckReader, role: 'editor' | 'viewer' = 'editor') {
  const result = read(deck, { role, place, what: 'content', after: undefined, limit: 100 })
  return isRefusal(result) ? result : result.text?.[0]
}
it('D08 D12 keeps two crossing strokes in one open native shape through movement, reopen, undo and replay [cap:SL-49] [cap:CMD-DECK-ADD-INK]', () => {
  const book = setup(),
    before = book.save()
  const draw = book.tries(mark)
  expect(isRefusal(draw)).toBe(false)
  if (isRefusal(draw)) return
  const deck = reopened(book.deck)
  expect(book.names(1)).toEqual(['Remarks'])
  expect(inspect(deck)).toMatchObject({ ink: strokes })
  expect(inspect(deck, 'viewer')).toMatchObject({ ink: strokes })
  const xml = OfficePackage.open(asFile(deck)).text(deck.slides[0]?.path ?? '') ?? ''
  const geometry = xml.split('<a:custGeom>')[1]?.split('</a:custGeom>')[0] ?? ''
  expect(geometry.match(/<a:moveTo>/g)).toHaveLength(2)
  expect(geometry.match(/<a:lnTo>/g)).toHaveLength(3)
  expect(geometry.match(/fill="none"/g)).toHaveLength(2)
  expect(geometry).not.toContain('<a:close')
  expect(xml).toContain('ED3535')
  const moved = book.does({
    edit: 'setPosition',
    shapes: [place],
    moveX: book.deck.size.width / 8,
    moveY: -book.deck.size.height / 8,
  })
  const shifted = strokes.map((line) => line.map(({ x, y }) => ({ x: x + 0.125, y: y - 0.125 })))
  expect(inspect(reopened(book.deck))).toMatchObject({ ink: shifted })
  book.shared.takeBack(moved)
  expect(inspect(book.deck)).toMatchObject({ ink: strokes })
  book.shared.takeBack(draw)
  expect(book.save()).toEqual(before)
  book.shared.replay(draw)
  book.shared.replay(moved)
  expect(inspect(reopened(book.deck))).toMatchObject({ ink: shifted })
})
it('D08 D12 saves horizontal and vertical strokes on the far slide edge with the entered endpoints [cap:SL-49] [cap:CMD-DECK-ADD-INK]', () => {
  for (const line of [
    [
      { x: 1, y: 0 },
      { x: 1, y: 1 },
    ],
    [
      { x: 0, y: 1 },
      { x: 1, y: 1 },
    ],
  ]) {
    const book = setup()
    expect(isRefusal(book.tries({ ...mark, strokes: [line] }))).toBe(false)
    expect(inspect(reopened(book.deck))).toMatchObject({ ink: [line] })
  }
})
it('D08 D12 refuses malformed, degenerate or excessive strokes atomically [cap:SL-49] [cap:CMD-DECK-ADD-INK]', () => {
  const book = setup(),
    before = book.save()
  const a = { x: 0, y: 0 },
    b = { x: 1, y: 1 }
  for (const invalid of [
    [],
    [[a]],
    [[a, a]],
    [
      [a, b],
      [b, b],
    ],
    [[a, { x: -0.01, y: 0 }]],
    [[a, { x: 0, y: 1.01 }]],
    [[a, b, { x: 2, y: 0 }]],
    Array.from({ length: 257 }, () => [a, b]),
    [Array.from({ length: 4096 }, (_, i) => (i % 2 === 1 ? a : b)), [a, b]],
  ]) {
    expect(isRefusal(book.tries({ ...mark, strokes: invalid }))).toBe(true)
    expect(book.save()).toEqual(before)
  }
  expect(isRefusal(book.tries({ ...mark, slide: 'Slide 99' }))).toBe(true)
  expect(book.save()).toEqual(before)
})
it('D08 D12 reads every point of a turned ink shape where PowerPoint draws it [cap:SL-49] [cap:CMD-DECK-ADD-INK]', () => {
  const book = setup(),
    { width, height } = book.deck.size
  book.does(mark)
  book.does({ edit: 'setPosition', shapes: [place], rotation: 90 })
  const turned = strokes.map((line) =>
      line.map(({ x, y }) => ({
        x: 0.5 - ((y - 0.5) * height) / width,
        y: 0.5 + ((x - 0.5) * width) / height,
      })),
    ),
    shown = inspect(reopened(book.deck))
  if (shown === undefined || isRefusal(shown)) throw new Error('The ink is missing')
  const drawn = shown.ink
  expect(drawn?.map((line) => line.length)).toEqual(turned.map((line) => line.length))
  for (const [i, line] of turned.entries())
    for (const [j, { x, y }] of line.entries()) {
      expect(drawn?.[i]?.[j]?.x).toBeCloseTo(x, 4)
      expect(drawn?.[i]?.[j]?.y).toBeCloseTo(y, 4)
    }
})
it('D08 D12 leaves an imported drawing with more points than one ink shape may hold out of the stroke list [cap:SL-49]', () => {
  const book = setup()
  book.does(mark)
  const zip = OfficePackage.open(asFile(book.deck)),
    path = zip.paths.find((p) => zip.text(p)?.includes('name="Remarks"')) ?? '',
    whole = zip.text(path) ?? '',
    [step = ''] = /<a:lnTo>.*?<\/a:lnTo>/.exec(whole) ?? []
  const withPoints = (count: number) => {
    zip.setBytes(path, new TextEncoder().encode(whole.replace(step, step.repeat(count - 4))))
    return inspect(readDeck(zip.save(), 'Imported').deck)
  }
  expect(withPoints(4096)).toHaveProperty('ink')
  expect(withPoints(4097)).not.toHaveProperty('ink')
})
