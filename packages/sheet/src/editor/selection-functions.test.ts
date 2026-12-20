import { expect, it } from 'vitest'
import { helpOf, suggestionsAt, wordsIn } from './formula-words.ts'

it('N05 distinguishes selections with and without repetition [cap:FN-COMBIN] [cap:FN-COMBINA]', () => {
  const names = suggestionsAt(wordsIn('=combi'), 6, [])?.list.map((entry) => entry.text)
  expect(names).toEqual(expect.arrayContaining(['COMBIN', 'COMBINA']))
  expect(helpOf('combin')?.says).toContain('without repetition')
  expect(helpOf('combina')?.says).toContain('with repetition')
  for (const name of ['COMBIN', 'COMBINA']) expect(helpOf(name)?.inputs).toEqual(['number', 'number_chosen'])
})
