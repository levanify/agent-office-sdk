import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { takesInWords } from './takes-in-words.ts'

it('T20 keeps every description in a compact catalog with two delimiters per hint [cap:ROUTE-FETCH]', () => {
  const edit = {
    name: 'update',
    takes: taking({ area: Schema.String.annotate({ description: 'Selection in points' }) }),
  }
  const single = takesInWords([edit]),
    several = takesInWords([edit, { name: 'clear', takes: taking({}) }])
  expect(single.takes.get('update')).toBe('{ area: string /* Selection in points */ }')
  expect(several.takes.get('update')).toBe('{area:text‹Selection in points›}')
})
