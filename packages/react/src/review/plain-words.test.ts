import { expect, it } from 'vitest'
import { plainWords } from './plain-words.ts'

it('U08 tells a person why something was not saved without the names that only an agent uses', () => {
  expect(plainWords('Ann has changed Sheet1!B1 since, in version 2: setCells')).toBe('Ann has changed Sheet1!B1 since, in version 2')
  expect(plainWords('Ann has changed Sheet1!B1 since, in version 2: Type in B1')).toBe('Ann has changed Sheet1!B1 since, in version 2: Type in B1')
})
