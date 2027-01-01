import { Schema } from 'effect'
import { Place } from '@office/core'
import { expect, it } from 'vitest'
import { emptyDeck } from '../file/empty-deck.ts'
import { shownAt } from './places.ts'

it('A05 names the slide size, the slide numbers, a 3D model and the design when another person holds them [cap:SL-51]', () => {
  const deck = emptyDeck('Plan')
  const at = (place: string) => shownAt(deck, Schema.decodeUnknownSync(Place)(place))
  expect([
    at(`part/${deck.main}/p:sldSz`),
    at(`part/${deck.main}/firstSlideNum`),
    at('part/ppt/media/ab12.glb'),
    at(`part/${deck.main}`),
    at('part/ppt/gone.xml'),
  ]).toEqual(['the slide size', 'the slide numbers', 'a 3D model', 'the design of the deck', undefined])
})
