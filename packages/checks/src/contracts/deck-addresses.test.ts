import { jsonSchema, readAs, actions } from '@office/core'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'

it('T01 A04 tells an agent how to inspect a slide before editing it [cap:ACTION-FETCH]', () => {
  const schema = Schema.Struct({
    properties: Schema.Struct({
      place: Schema.Struct({ description: Schema.String }),
      what: Schema.Struct({ enum: Schema.Array(Schema.String) }),
    }),
  })
  const { place, what } = Schema.decodeUnknownSync(schema)(jsonSchema(actions.fetch.input)).properties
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
    expect(Result.isSuccess(readAs(actions.fetch.input, { id: 'deck', what: 'object', place: example }))).toBe(true)
  }
})
