import { jsonSchema, readAs, actions } from '@office/core'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'

it('T01 A04 gives agents the slide text fit address alongside the formatting address [cap:SL-17] [cap:ACTION-FETCH]', () => {
  const hints = Schema.decodeUnknownSync(
    Schema.Struct({ properties: Schema.Struct({ place: Schema.Struct({ description: Schema.String }) }) }),
  )(jsonSchema(actions.fetch.input)).properties.place.description
  const example = 'Text fit of Slide 1/Title 1'
  expect(hints).toContain(example)
  expect(hints).toContain('Text format of Slide 1/Title 1')
  expect(Result.isSuccess(readAs(actions.fetch.input, { id: 'deck', what: 'object', place: example }))).toBe(true)
})
