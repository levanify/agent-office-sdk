import { expect, it } from 'vitest'
import { z } from 'zod'
import { takesInWords } from './takes-in-words.ts'

it('T20 keeps every description in a compact catalog with two delimiters per hint [cap:ROUTE-FETCH]', () => {
  const edit = { name: 'update', takes: z.strictObject({ area: z.string().describe('Selection in points') }) }
  const single = takesInWords([edit]), several = takesInWords([edit, { name: 'clear', takes: z.strictObject({}) }])
  expect(single.takes.get('update')).toBe('{ area: string /* Selection in points */ }')
  expect(several.takes.get('update')).toBe('{area:text‹Selection in points›}')
})
