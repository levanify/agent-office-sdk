import { z } from 'zod'
import { taking } from './action.ts'
import { id } from './fields.ts'
export const recordOrder = z
  .array(taking({ field: id, direction: z.enum(['asc', 'desc']) }))
  .min(1)
  .max(64)
export type RecordOrder = Readonly<z.infer<typeof recordOrder>>

export const recordGrid = taking({
  columns: z.array(id).min(1).max(256).readonly(),
  frozen: z.int().nonnegative().max(256),
})
export type RecordGrid = Readonly<z.infer<typeof recordGrid>>
export const recordReads = Object.freeze({
  recordOrder: recordOrder
    .optional()
    .describe(
      'Private order for a records object read. Set place to the table ID. Supply distinct field IDs in order of precedence. Nulls sort last.',
    ),

  recordGrid: recordGrid
    .optional()
    .describe(
      'Private records object read. Use a table ID as place, unique columns in display order and the number to freeze on the left. Repeat this view for each page.',
    ),
})
