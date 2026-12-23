import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { checkPackage, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { TryDeck, asFile } from '../decks/try-deck.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const blank = { edit: 'addSlide', layout: 'Blank', where: 'end' } as const
function start() {
  const file = new TryDeck()
  file.does(blank, blank)
  for (const [slide, name] of [
    ['Slide 1', 'Alpha'],
    ['Slide 2', 'Bravo'],
  ] as const) {
    file.does({
      edit: 'setDiagram',
      action: 'create',
      slide,
      name,
      layout: 'right',
      position: { x: 40, y: 60, width: 360, height: 160 },
      nodes: [
        { id: 1, parent: null, text: name },
        { id: 2, parent: 1, text: 'Staff' },
      ],
    })
  }
  return file
}
function drawings(bytes: Uint8Array) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  return pack.paths
    .filter((path) => /^ppt\/diagrams\/drawing[^/]*\.xml$/.test(path))
    .map((path) => textOf(pack.xml(path)))
    .sort()
}
const rename = (diagram: string, text: string) => ({
  edit: 'setDiagram' as const,
  action: 'rename' as const,
  diagram,
  id: 1,
  text,
})
it('D08 copies a hierarchy to a second slide with an existing drawing and retitles it after PPTX reimport [cap:SL-26] [cap:CMD-DECK-SET-DIAGRAM] [cap:CMD-DECK-COPY-SHAPES]', () => {
  const file = start()
  const show = decks.open(file.save(), { context: file.context })
  try {
    const copy = { edit: 'copyShapes' as const, shapes: ['Slide 1/Alpha'], to: 'Slide 2' }
    done(show.edit([copy]))
    const packageBytes = done(show.exportOffice()).bytes
    expect(drawings(packageBytes)).toEqual(['AlphaStaff', 'AlphaStaff', 'BravoStaff'])
    done(show.undo())
    expect(drawings(done(show.exportOffice()).bytes)).toEqual(['AlphaStaff', 'BravoStaff'])
    done(show.redo())
    expect(drawings(done(show.exportOffice()).bytes)).toEqual(['AlphaStaff', 'AlphaStaff', 'BravoStaff'])
    const again = done(decks.importOffice(packageBytes, 'Twin.pptx', { context: file.context }))
    try {
      done(again.edit([rename('Slide 2/Alpha', 'Charlie'), { edit: 'deleteShapes', shapes: ['Slide 1/Alpha'] }]))
      expect(drawings(done(again.exportOffice()).bytes)).toEqual(['BravoStaff', 'CharlieStaff'])
      expect(done(again.read({ what: 'object', place: 'Slide 2/Alpha' }))).toMatchObject({
        objects: [
          {
            diagram: {
              nodes: [
                { id: 1, text: 'Charlie' },
                { id: 2, parent: 1, text: 'Staff' },
              ],
            },
          },
        ],
      })
    } finally {
      again.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D08 assigns independent drawings when retitling a diagram copied on the same slide [cap:SL-26] [cap:CMD-DECK-SET-DIAGRAM] [cap:CMD-DECK-COPY-SHAPES]', () => {
  const file = start()
  file.does({ edit: 'copyShapes', to: 'Slide 1', shapes: ['Slide 1/Alpha'] })
  const [original, duplicate] = file.shapes(1)
  const slide = file.deck.slides[0]
  if (!original || !duplicate || !slide) throw new Error('Expected both shapes on the first slide')
  const change = file.does(rename(slide.id + '/' + duplicate.id, 'Delta'))
  expect(drawings(asFile(file.deck))).toEqual(['AlphaStaff', 'BravoStaff', 'DeltaStaff'])
  file.shared.takeBack(change)
  expect(drawings(asFile(file.deck))).toEqual(['AlphaStaff', 'AlphaStaff', 'BravoStaff'])
  file.shared.replay(change)
  file.does({ edit: 'deleteShapes', shapes: [slide.id + '/' + original.id] })
  expect(drawings(asFile(file.deck))).toEqual(['BravoStaff', 'DeltaStaff'])
})
