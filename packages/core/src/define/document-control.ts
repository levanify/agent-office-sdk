import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
const option = giving({
  value: Schema.String.check(Schema.isPattern(/^[A-Za-z0-9][A-Za-z0-9_.-]{0,39}$/)),
  label: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(80)),
})
export const documentControl = giving({
  options: Schema.Array(option).check(Schema.isMinLength(2), Schema.isMaxLength(32)),
  selected: option.schema.fields.value,
  status: Schema.Boolean,
  binding: Schema.optional(Schema.String),
  access: Schema.optional(word(['fixed', 'fill'])),
})
