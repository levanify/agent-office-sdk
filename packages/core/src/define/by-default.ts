import * as Effect from 'effect/Effect'
import * as Schema from 'effect/Schema'

export const byDefault = <S extends Schema.Top>(schema: S, value: S['Encoded']) =>
  schema.pipe(Schema.withDecodingDefault(Effect.succeed(value))).annotate({ default: value })
