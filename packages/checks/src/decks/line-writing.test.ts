import { expect, it } from 'vitest'
import { TryDeck } from './try-deck.ts'

it('D08 refuses writing instructions for a connector before it can be inserted without its text box [cap:SL-16] [cap:CMD-DECK-ADD-SHAPE]', () => {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  const before = file.save()
  for (const kind of ['line', 'bentConnector3', 'curvedConnector2']) {
    const result = file.tries({
      edit: 'addShape',
      slide: 'Slide 1',
      position: { x: 24, y: 64, width: 200, height: 10 },
      kind,
      look: { textBox: { writingMode: 'vertical' } },
    })
    expect(result).toMatchObject({ refused: 'invalid' })
    expect(file.save()).toEqual(before)
  }
})
