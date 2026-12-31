import * as Result from 'effect/Result'
import * as Schema from 'effect/Schema'

export class Unread {
  readonly schema: Schema.Constraint
  readonly given: unknown
  constructor(schema: Schema.Constraint, given: unknown) {
    this.schema = schema
    this.given = given
    Object.freeze(this)
  }
}
export function readAs<S extends Schema.ConstraintDecoder<unknown>>(
  schema: S,
  given: unknown,
): Result.Result<S['Type'], Unread> {
  return Result.mapError(Schema.decodeUnknownResult(schema)(given), () => new Unread(schema, given))
}
