import { actions } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'

it('T01 A04 gives agents the slide text fit address alongside the formatting address [cap:SL-17] [cap:ACTION-FETCH]', () => {
  const hints = z
    .object({ properties: z.object({ place: z.object({ description: z.string() }) }) })
    .parse(z.toJSONSchema(actions.fetch.input, { unrepresentable: 'any' })).properties.place.description
  const example = 'Text fit of Slide 1/Title 1'
  expect(hints).toContain(example)
  expect(hints).toContain('Text format of Slide 1/Title 1')
  expect(actions.fetch.input.safeParse({ id: 'deck', what: 'object', place: example }).success).toBe(true)
})
