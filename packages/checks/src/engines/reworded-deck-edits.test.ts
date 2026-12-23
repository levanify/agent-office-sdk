import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'

const described = new Map(commands().map(({ id, purpose }) => [id, purpose]))
const lengthOf = (id: string): number => described.get(id)?.length ?? Infinity

it('T20 describes the deck edit addChart to agents in at most 70 characters [cap:CMD-DECK-ADD-CHART]', () => {
  expect(lengthOf('CMD-DECK-ADD-CHART')).toBeLessThanOrEqual(70)
})
it('T20 describes the deck edit deleteShapes to agents in at most 70 characters [cap:CMD-DECK-DELETE-SHAPES]', () => {
  expect(lengthOf('CMD-DECK-DELETE-SHAPES')).toBeLessThanOrEqual(70)
})
it('T20 describes the deck edit setNavigation to agents in at most 100 characters [cap:CMD-DECK-SET-NAVIGATION]', () => {
  expect(lengthOf('CMD-DECK-SET-NAVIGATION')).toBeLessThanOrEqual(100)
})
