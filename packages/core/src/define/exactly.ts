import * as Schema from 'effect/Schema'

export const exactly = <const Fields extends Schema.Struct.Fields>(fields: Fields): Schema.Struct<Fields> => {
  const known = Schema.Struct(fields),
    others = Schema.String.check(Schema.makeFilter((key) => !Object.hasOwn(fields, key)))
  return known.rebuild(Schema.StructWithRest(known, [Schema.Record(others, Schema.Never)]).ast)
}
export const named = <Key extends Schema.Record.Key & Schema.Codec<string, string>, Value extends Schema.Top>(
  key: Key,
  value: Value,
) => {
  const known = Schema.Record(key, value),
    fits = Schema.is(key),
    others = Schema.String.check(Schema.makeFilter((name) => !fits(name)))
  return known.rebuild(Schema.StructWithRest(Schema.Struct({}), [known, Schema.Record(others, Schema.Never)]).ast)
}
