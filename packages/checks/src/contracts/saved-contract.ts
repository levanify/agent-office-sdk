import { taking, roles } from '@office/core'
import { Schema } from 'effect'

const Role = Schema.Literals(roles),
  Words = Schema.Array(Schema.String),
  Anything = Schema.Unknown
const Action = taking({
  kind: Schema.String,
  role: Role,
  does: Schema.String,
  roles: Schema.optional(Schema.Record(Schema.String, Role)),
  order: Schema.optional(Schema.String),
  input: Schema.optionalKey(Anything),
  reply: Schema.optionalKey(Anything),
  errors: Words,
})
const Edit = taking({
  name: Schema.String,
  does: Schema.String,
  role: Role,
  refuses: Words,
  input: Schema.optionalKey(Anything),
  example: Schema.optionalKey(Anything),
})
const Step = taking({
  version: Schema.Int,
  stored: Schema.optionalKey(Anything),
  older: Schema.optional(Schema.Record(Schema.String, Anything)),
})
export const Saved = taking({
  version: Schema.String,
  speaks: Words,
  refusals: Words,
  addresses: Words,
  actions: Schema.Record(Schema.String, Action),
  edits: Schema.Record(Schema.String, Schema.Array(Edit)),
  browser: taking({ sends: Schema.optionalKey(Anything), hears: Schema.optionalKey(Anything) }),
  recorded: Schema.Record(Schema.String, Schema.Record(Schema.String, Step)),
  components: Schema.Record(Schema.String, Schema.String),
})
export type SavedContract = typeof Saved.Type
export type SavedAction = typeof Action.Type
export type SavedEdit = typeof Edit.Type
export type SavedStep = typeof Step.Type
