import { isRefusal } from '@office/core'
import { pages, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { picturePainter } from '@office/server'
import { expect, it } from 'vitest'
import { pngDots } from './png-dots.ts'
import { asFile, filled, TryDeck } from './try-deck.ts'

const painter = await picturePainter(new URL('../../../draw/fonts/', import.meta.url))
const colours = ['#C00000', '#00A000', '#0000C0'] as const
const numbers = (colour: string): readonly number[] =>
  [1, 3, 5].map((from) => Number.parseInt(colour.slice(from, from + 2), 16))
function marked(): TryDeck {
  const file = filled()
  colours.forEach((fill, i) => {
    file.does(
      {
        edit: 'addShape',
        slide: `Slide ${i + 1}`,
        kind: 'rect',
        name: 'Mark',
        position: { x: 0, y: 0, width: 96, height: 54 },
      },
      { edit: 'setShapeStyle', shapes: [`Slide ${i + 1}/Mark`], look: { fill, line: 'none' } },
    )
  })
  return new TryDeck(saveSnapshot(readDeck(asFile(file.deck)).deck))
}
async function stills(deck: DeckReader, chosen: Parameters<typeof pages>[3], width: number) {
  const all = pages(deck, undefined, painter.fonts, chosen)
  if (isRefusal(all)) throw new Error(all.message)
  return Promise.all(
    Array.from({ length: all.count }, async (_, i) => {
      const made = await painter.still(all, i, { format: 'png', width })
      if (isRefusal(made)) throw new Error(made.message)
      const dots = pngDots(made.bytes)
      return { size: [dots.width, dots.height], mark: dots.at(0.05, 0.05), corner: dots.at(0.99, 0.02) }
    }),
  )
}

it('R01 shows each chosen slide of a changed file in its own picture, with the width and background asked for [cap:SL-64]', async () => {
  const { deck } = marked(),
    made = await stills(deck, { numbers: [3, 1], background: '#123456' }, 640)
  expect(made).toEqual([
    { size: [640, 360], mark: numbers(colours[2]), corner: numbers('#123456') },
    { size: [640, 360], mark: numbers(colours[0]), corner: numbers('#123456') },
  ])
})
it('R01 follows the order of the slides and their own background in still pictures [cap:SL-64]', async () => {
  const file = marked()
  file.does(
    { edit: 'moveSlides', slides: ['Slide 3'], where: 'start' },
    { edit: 'setBackground', slides: ['Slide 1'], background: '#808080' },
  )
  const made = await stills(file.deck, {}, 320)
  expect(made.map((picture) => picture.mark)).toEqual([2, 0, 1].map((i) => numbers(colours[i] ?? '')))
  expect(made[0]).toMatchObject({ size: [320, 180], corner: numbers('#808080') })
  expect(made[1]?.corner).toEqual(numbers('#FFFFFF'))
})
