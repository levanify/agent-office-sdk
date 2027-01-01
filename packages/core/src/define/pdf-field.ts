import * as Schema from 'effect/Schema'
import { listOf } from './ids.ts'
import { giving } from './action.ts'

const widget = giving({
  id: Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/)),
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  tab: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(4096)),
  framed: Schema.optional(Schema.Boolean),
  pageId: Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/)),
  left: Schema.Finite,
  bottom: Schema.Finite,
  right: Schema.Finite,
  top: Schema.Finite,
  on: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(64))),
})
export const pdfField = giving({
  fieldId: Schema.String.check(Schema.isPattern(/^f_[1-9][0-9]{0,4}g0R$/)),
  name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
  kind: Schema.Literals(['text', 'checkbox', 'radio', 'choice']),
  readOnly: Schema.Boolean,
  required: Schema.Boolean,
  maxLength: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(200)),
  value: Schema.Union([Schema.String.check(Schema.isMaxLength(200)), Schema.Boolean]),
  options: listOf(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))).check(Schema.isMaxLength(128)),
  widgets: listOf(widget).check(Schema.isMinLength(1), Schema.isMaxLength(128)),
})
