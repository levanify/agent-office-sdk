import * as Schema from 'effect/Schema'
import { listOf } from './ids.ts'
import { oneBy } from './one-by.ts'
import { giving, taking } from './action.ts'
import { version } from './fields.ts'

const requestId = Schema.String.check(Schema.isPattern(/^[A-Za-z0-9_-]{8,64}$/)).annotate({
  description: 'Your own ID for this merge. Send it again to get the same files, or to cancel.',
})
const scalar = Schema.Union([Schema.String.check(Schema.isMaxLength(2_000)), Schema.Finite, Schema.Null])
const recipient = taking({
  name: Schema.optional(Schema.String.check(Schema.isMaxLength(200))).annotate({
    description: 'File name without an ending.',
  }),
  values: Schema.Record(
    Schema.String,
    Schema.Union([scalar, Schema.Array(Schema.Record(Schema.String, scalar)).check(Schema.isMaxLength(500))]),
  ).annotate({ description: 'Slot values as in the edit populate. null leaves an optional slot blank.' }),
})
export const mergeJob = oneBy('action', [
  taking({
    action: Schema.Literal('document.mailMerge'),
    requestId,
    revision: version,
    name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
      description: 'ZIP name without an ending.',
    }),
    recipients: listOf(recipient).check(Schema.isMinLength(1), Schema.isMaxLength(500)),
  }),
  taking({ action: Schema.Literal('document.cancelMerge'), requestId }),
]).annotate({
  description:
    'Document only, format office, editor access and current revision. Fill the {{slots}} once for each recipient and get a ZIP with one clean file each. The template does not change.',
})
const row = Schema.Int.check(Schema.isGreaterThan(0)).annotate({ description: 'Place in recipients, from 1.' })
export const mergeOutput = giving({
  files: listOf(giving({ row, name: Schema.String })).check(Schema.isMaxLength(500)),
  refused: listOf(giving({ row, refused: Schema.String, message: Schema.String }))
    .check(Schema.isMaxLength(500))
    .annotate({ description: 'Recipients without a file, and why. Tell the person.' }),
})
