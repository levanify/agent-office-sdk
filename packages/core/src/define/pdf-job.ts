import * as Schema from 'effect/Schema'
import { listOf } from './ids.ts'
import { oneBy } from './one-by.ts'
import { giving, taking } from './action.ts'
import { id, version } from './fields.ts'

const name = Schema.String.check(Schema.isPattern(/^[A-Za-z0-9][A-Za-z0-9 _-]{0,63}$/)).annotate({
  description: 'File name without an extension or path.',
})
const reference = Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/))
const pages = listOf(reference)
  .check(Schema.isMinLength(1), Schema.isMaxLength(512))
  .annotate({ description: 'Distinct page IDs from pdf.pages in output order.' })
const source = taking({ id, revision: version, pages: Schema.optional(pages) })
export const pdfJob = oneBy('action', [
  taking({
    action: Schema.Literal('pdf.combine'),
    name,
    revision: version,
    pages: Schema.optional(pages),
    files: listOf(source).check(Schema.isMinLength(1), Schema.isMaxLength(7)),
  }),
  taking({
    action: Schema.Literal('pdf.split'),
    name,
    revision: version,
    output: Schema.Literals(['pdf', 'zip']),
    partitions: listOf(taking({ name, pages })).check(Schema.isMinLength(1), Schema.isMaxLength(16)),
  }),
]).annotate({
  description:
    'Preview, may change. Works only where the server has PDF editing. PDF only. Editor access and current revisions required on all sources. Combine this PDF followed by files, or split into one PDF or a ZIP of disjoint partitions.',
})
export const pdfOutput = listOf(
  giving({
    name: Schema.String,
    pages: listOf(giving({ id, revision: version, page: reference })).check(
      Schema.isMinLength(1),
      Schema.isMaxLength(512),
    ),
    omitted: Schema.Natural.annotate({
      description: 'Links removed because their destination is outside this output.',
    }),
  }),
)
  .check(Schema.isMinLength(1), Schema.isMaxLength(16))
  .annotate({ description: 'Preview, may change. The PDF files that a pdfJob made.' })
