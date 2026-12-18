import { expect, it } from 'vitest'
import { plainWords } from './plain-words.ts'

it('U08 tells a person why something was not saved without the names that only an agent uses', () => {
  expect(plainWords('This cell is protected. Somebody who knows the password can take the protection off with protectSheet')).toBe('This cell is protected. Somebody who knows the password can take the protection off')
  expect(plainWords('This would delete a formula. Add "overFormulas": true to do it anyway.')).toBe('This would delete a formula.')
  expect(plainWords('Ann has changed Sheet1!B1 since, in version 2: setCells')).toBe('Ann has changed Sheet1!B1 since, in version 2')
  expect(plainWords('Ann has changed Sheet1!B1 since, in version 2: Type in B1')).toBe('Ann has changed Sheet1!B1 since, in version 2: Type in B1')
})
