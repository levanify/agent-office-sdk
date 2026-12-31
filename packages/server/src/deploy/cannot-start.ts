import { Schema } from 'effect'
export class CannotStart extends Schema.TaggedError<CannotStart>()('CannotStart', {
  message: Schema.String,
  cause: Schema.optional(Schema.Defect()),
}) {}
