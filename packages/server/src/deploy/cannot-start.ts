import { Schema } from 'effect'
export class CannotStart extends Schema.TaggedError<CannotStart, { readonly brand: unique symbol }>()('CannotStart', {
  message: Schema.String,
  cause: Schema.optional(Schema.Defect()),
}) {}
