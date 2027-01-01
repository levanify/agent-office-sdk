import * as Schema from 'effect/Schema'
import * as SchemaGetter from 'effect/SchemaGetter'

export const turnedInto = <S extends Schema.Top, T>(from: S, make: (value: S['Type']) => T) =>
  from.pipe(
    Schema.decodeTo(
      Schema.declare((_value): _value is T => true),
      {
        decode: SchemaGetter.transform(make),
        encode: SchemaGetter.forbidden(() => 'This is read in one direction only'),
      },
    ),
  )
export const madeFirst = <S extends Schema.Top>(make: (value: unknown) => S['Encoded'], to: S) =>
  Schema.Unknown.pipe(
    Schema.decodeTo(to, {
      decode: SchemaGetter.transform(make),
      encode: SchemaGetter.transform((value: S['Encoded']): unknown => value),
    }),
  )
