import { expect, it } from 'vitest'
import { allowedInDocuments, documentPrefixes } from './document-names.ts'

it('P11 says of every element and attribute of a document whether a copy for others has it', () => {
  expect(allowedInDocuments().undecided(documentPrefixes)).toEqual([])
})
