import { expect, it } from 'vitest'
import { inFileOrder } from '@office/draw/editor'
import { deck } from '../public.ts'
import { uploadsOf } from '../returned/made-upload.ts'
import { placeInDeck } from './place-in-deck.ts'

it('S04 links, comments and sources stand in the order of the slides, with the words beside them or their cell', () => {
  const live = uploadsOf(deck).liveDeck().does(
    { edit: 'linkTo', at: 'Slide 2/Table 2/C3', artifact: 'a_1', address: 'Model!C12' }, { edit: 'linkTo', at: 'Slide 2/Table 2/B2', artifact: 'a_1', address: 'Model!C12' }, { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' },
    { edit: 'citeSource', at: 'Slide 3/Oval 2', web: 'https://example.com/report', quote: '120' }, { edit: 'citeSource', at: 'Slide 2', web: 'https://example.com/report', quote: '120' },
  ).deck, said = (list: Parameters<typeof inFileOrder>[0]): readonly string[] => inFileOrder(list, (at) => placeInDeck(live, at)).map((p) => p.said)
  expect(said(live.margin.links)).toEqual([expect.stringMatching(/^Slide 1, .* 48\.2/), 'Slide 2, Table 2, B2', 'Slide 2, Table 2, C3'])
  expect(said(live.margin.sources)).toEqual(['Slide 2', 'Slide 3, Oval 2'])
})
