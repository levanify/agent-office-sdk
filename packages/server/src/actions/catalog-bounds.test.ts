import { expect, it } from 'vitest'
import { z } from 'zod'
import { takesInWords } from './takes-in-words.ts'

it('T20 shares frequent short bounds and keeps distinct ranges readable in a single edit [cap:ROUTE-FETCH]', () => {
  const edits = Array.from({ length: 24 }, (_, i) => ({
    name: 'paint' + i,
    takes: z.strictObject({
      opacity: z.number().min(0).max(1),
      index: z.int().min(0).max(255),
      ...(i < 2 ? { radius: z.number().min(1).max(9) } : {}),
    }),
  }))
  const catalog = takesInWords(edits)
  const values = Object.entries(catalog.shared)
  const opacity = values.find(([, value]) => value === 'N 0..1')?.[0]
  const index = values.find(([, value]) => value === 'I 0..255')?.[0]
  expect(opacity).toBeDefined()
  expect(index).toBeDefined()
  expect(index).not.toEqual(opacity)
  for (const [i, edit] of edits.entries())
    expect(catalog.takes.get(edit.name)).toBe(
      '{opacity:' + opacity + ',index:' + index + (i < 2 ? ',radius:N 1..9' : '') + '}',
    )
  expect(takesInWords(edits.slice(0, 1)).takes.get('paint0')).toBe(
    '{ opacity: number 0..1, index: whole number 0..255, radius: number 1..9 }',
  )
})
