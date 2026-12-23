import { z } from 'zod'
import { giving, taking } from './action.ts'
import { version } from './fields.ts'

const requestId = z
  .string()
  .regex(/^[A-Za-z0-9_-]{8,64}$/)
  .describe('Your own ID for this merge. Send it again to get the same files, or to cancel.')
const scalar = z.union([z.string().max(2_000), z.number(), z.null()])
const recipient = taking({
  name: z.string().max(200).optional().describe('File name without an ending.'),
  values: z
    .record(z.string(), z.union([scalar, z.array(z.record(z.string(), scalar)).max(500)]))
    .describe('Slot values as in the edit populate. null leaves an optional slot blank.'),
})
export const mergeJob = z
  .discriminatedUnion('action', [
    taking({
      action: z.literal('document.mailMerge'),
      requestId,
      revision: version,
      name: z.string().min(1).max(200).describe('ZIP name without an ending.'),
      recipients: z.array(recipient).min(1).max(500).readonly(),
    }),
    taking({ action: z.literal('document.cancelMerge'), requestId }),
  ])
  .describe(
    'Document only, format office, editor access and current revision. Fill the {{slots}} once for each recipient and get a ZIP with one clean file each. The template does not change.',
  )
const row = z.int().positive().describe('Place in recipients, from 1.')
export const mergeOutput = giving({
  files: z
    .array(giving({ row, name: z.string() }))
    .max(500)
    .readonly(),
  refused: z
    .array(giving({ row, refused: z.string(), message: z.string() }))
    .max(500)
    .readonly()
    .describe('Recipients without a file, and why. Tell the person.'),
})
