import { expect, it } from 'vitest'
import { inFileOrder } from '@office/draw/editor'
import { deck } from '../public.ts'
import { uploadsOf } from '../returned/made-upload.ts'
import { placeInDeck } from './place-in-deck.ts'

it('D09 names the merged cell for a discussion on a cell that it covers, and the own cell after the split [cap:SL-52]', () => {
  const live = uploadsOf(deck).liveDeck().does({ edit: 'addComment', at: 'Slide 2/Table 2/B2', text: 'Net?' }),
    merge = { edit: 'mergeTableCells', table: 'Slide 2/Table 2', cells: 'A1:B2' },
    said = (): readonly string[] =>
      inFileOrder(live.deck.margin.comments, (at) => placeInDeck(live.deck, at)).map((p) => p.said)
  live.does({ ...merge, merge: true })
  expect(said()).toEqual(['Slide 2, Table 2, A1'])
  live.does({ ...merge, merge: false })
  expect(said()).toEqual(['Slide 2, Table 2, B2'])
})
