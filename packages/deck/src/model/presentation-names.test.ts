import { expect, it } from 'vitest'
import { allowedInDecks, presentationPrefixes } from './presentation-names.ts'

it('P11 says of every element and attribute of a presentation whether a copy for others has it', () => {
  expect(allowedInDecks().undecided(presentationPrefixes)).toEqual([])
})
