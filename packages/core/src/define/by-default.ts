import { Effect, Schema } from 'effect'

export const byDefault = <S extends Schema.Top>(schema: S, value: S['Encoded']) =>
  schema.pipe(Schema.withDecodingDefault(Effect.succeed(value))).annotate({ default: value })
