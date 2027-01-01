import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { word } from './action.ts'
import { listOf, nonEmpty, record, someOf, told } from './ids.ts'
import { jsonSchema } from './json-schema.ts'

it('T13 says of a record and a list that nobody may change them, and says one choice as a list of choices [cap:WORK-K1]', () => {
  const kind = word(['sheet', 'deck'])
  for (const kept of [
    record({ kind }),
    told({ kind }),
    listOf(kind),
    nonEmpty(kind),
    someOf(kind),
    listOf(kind).check(Schema.isMaxLength(3)),
    record({ kind }).annotate({ description: 'Its kind' }),
  ])
    expect(jsonSchema(kept)).toMatchObject({ readOnly: true })
  expect(jsonSchema(Schema.Struct({ kind: Schema.Array(kind) }))).not.toHaveProperty('properties.kind.readOnly')
  expect(jsonSchema(Schema.Literals(['folder']))).toMatchObject({ type: 'string', enum: ['folder'] })
  expect(jsonSchema(Schema.Literal('folder'))).toMatchObject({ type: 'string', const: 'folder' })
})
it('T13 keeps what a reader of the schema changed, in a field that is needed and in one that may be missing [cap:WORK-K1]', () => {
  const kind = word(['sheet', 'deck']),
    only = jsonSchema(Schema.Struct({ one: kind, more: Schema.optional(kind) }), 'output', (ast, printed) =>
      ast === kind.ast ? { ...printed, 'x-known': ['deck'], description: 'A deck' } : printed,
    )
  for (const field of ['one', 'more'])
    expect(only).toHaveProperty(`properties.${field}`, { type: 'string', 'x-known': ['deck'], description: 'A deck' })
})
