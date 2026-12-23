import { mergeOutput } from './merge-job.ts'
import { pdfOutput } from './pdf-job.ts'
import { z } from 'zod'
import { forms, giving, word } from './action.ts'
import { answer, id, next, staleNumbers } from './fields.ts'

export const downloadReply = giving({
  pdfOutput: pdfOutput.optional(),
  mergeOutput: mergeOutput.optional(),
  status: word(['ready', 'waiting_for_approval', 'cancelled']),
  url: z.string().optional(),
  expires: z.string().optional(),
  protectUrl: z
    .string()
    .optional()
    .describe(
      'The page where a person can take this copy locked with a password instead. Pass it on, and never ask for the password in a chat',
    ),
  approvalUrl: z.string().optional(),
  copy: word(['full', 'clean', 'numbers', 'refresh']).optional(),
  revision: z.int().optional(),
  draft: id.optional().describe('It is this draft, and not the file. Say so to whoever gets it'),
  warningCount: z.int().optional().describe('Total warnings on this copy across all pages'),
  confirmableCount: z.int().optional().describe('Number of old inputs eligible for confirmation'),
  notCurrent: z.optional(staleNumbers.notCurrent),
  notCheckable: staleNumbers.notCheckable,
  listUrl: z
    .string()
    .optional()
    .describe('All numbers in it that are not current, as a second file. It belongs to the first one, so give both'),
  notExact: z
    .array(z.string())
    .max(200)
    .optional()
    .describe('What a PDF or a picture shows only approximately. Say so to whoever gets it'),
  notes: z.array(z.string()).max(10).optional(),
  next,
  ...answer,
}).meta(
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
