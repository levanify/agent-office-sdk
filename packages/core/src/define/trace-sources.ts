import { z } from 'zod'
import { giving, word } from './action.ts'
import { id, traceState } from './fields.ts'

export const traceSources = z
  .array(
    giving({
      place: z.string(),
      id: id.optional(),
      pivotRow: id
        .optional()
        .describe(
          'Stable source row of a direct pivot contribution. Use as place in a content read to inspect the row.',
        ),
      link: z.string().optional().describe('The ID of the link, for a linked number'),
      from: z.string(),
      state: word(traceState)
        .optional()
        .describe(
          'cited: a source is named. no_source: typed, and nothing says where it is from. calculated: from what stands below it, one step deeper. The others are about a linked number, as in notCurrent',
        ),
      by: z.string().optional().describe('Who typed it last. With "when", for a number without a source'),
      when: z.string().optional(),
      depth: z.int().optional(),
      value: z.string().optional(),
      lastKnown: z.string().optional().describe('For gone: what the source said last. Not a number to use'),
      now: z.string().optional().describe('What the source says now, when that has changed'),
    }),
  )
  .optional()
