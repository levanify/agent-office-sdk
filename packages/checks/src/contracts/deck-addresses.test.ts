import { actions } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'

it('T01 A04 tells an agent how to inspect a slide before editing it [cap:ACTION-FETCH]', () => {
  const schema = z.object({
    properties: z.object({
      place: z.object({ description: z.string() }),
      what: z.object({ enum: z.array(z.string()) }),
    }),
  })
  const { place, what } = schema.parse(z.toJSONSchema(actions.fetch.input, { unrepresentable: 'any' })).properties
  expect(what.enum).toContain('object')
  expect(place.description).toContain('Revenue!A1:F20')
  expect(place.description).toContain('spreadsheet history')
  for (const example of [
    'Background of Slide 1',
    'Theme of Slide 1',
    'Slide designs',
    'Slide sections',
    'Slide numbers',
    'Text format of Slide 1/Title 1',
  ]) {
    expect(place.description).toContain(example)
    expect(actions.fetch.input.safeParse({ id: 'deck', what: 'object', place: example }).success).toBe(true)
  }
})
