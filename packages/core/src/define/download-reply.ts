import { mergeOutput } from './merge-job.ts'
import { pdfOutput } from './pdf-job.ts'
import { Schema } from 'effect'
import { forms, giving, word } from './action.ts'
import { answer, id, next, staleNumbers } from './fields.ts'

export const downloadReply = giving({
  pdfOutput: Schema.optional(pdfOutput),
  mergeOutput: Schema.optional(mergeOutput),
  status: word(['ready', 'waiting_for_approval', 'cancelled']),
  url: Schema.optional(Schema.String),
  expires: Schema.optional(Schema.String),
  protectUrl: Schema.optional(
    Schema.String.annotate({
      description:
        'The page where a person can take this copy locked with a password instead. Pass it on, and never ask for the password in a chat',
    }),
  ),
  approvalUrl: Schema.optional(Schema.String),
  copy: Schema.optional(word(['full', 'clean', 'numbers', 'refresh'])),
  revision: Schema.optional(Schema.Int),
  draft: Schema.optional(id.annotate({ description: 'It is this draft, and not the file. Say so to whoever gets it' })),
  warningCount: Schema.optional(Schema.Int.annotate({ description: 'Total warnings on this copy across all pages' })),
  confirmableCount: Schema.optional(
    Schema.Int.annotate({ description: 'Number of old inputs eligible for confirmation' }),
  ),
  notCurrent: Schema.optional(staleNumbers.notCurrent),
  notCheckable: staleNumbers.notCheckable,
  listUrl: Schema.optional(
    Schema.String.annotate({
      description:
        'All numbers in it that are not current, as a second file. It belongs to the first one, so give both',
    }),
  ),
  notExact: Schema.optional(
    Schema.Array(Schema.String)
      .check(Schema.isMaxLength(200))
      .annotate({ description: 'What a PDF or a picture shows only approximately. Say so to whoever gets it' }),
  ),
  notes: Schema.optional(Schema.Array(Schema.String).check(Schema.isMaxLength(10))),
  next,
  ...answer,
}).annotate(
  forms('status', {
    ready: [
      'url',
      'expires',
      'protectUrl?',
      'copy',
      'revision',
      'notCurrent',
      'warningCount?',
      'confirmableCount?',
      'draft?',
      'notCheckable?',
      'listUrl?',
      'notExact?',
      'notes?',
      'pdfOutput?',
      'mergeOutput?',
      'next?',
    ],
    waiting_for_approval: ['approvalUrl'],
    cancelled: [],
  }),
)
