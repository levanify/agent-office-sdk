import { z } from 'zod'
import { giving, taking } from './action.ts'

const field = z.string().min(1).max(200)
const unit = z.enum(['hours', 'days', 'seconds'])
export type DurationUnit = z.infer<typeof unit>
export const recordGroup = taking({
  dimensions: z.array(field).min(1).max(32).readonly(),
  duration: field.optional(),
  unit: unit.optional(),
})
export type RecordGroup = Readonly<z.infer<typeof recordGroup>>
export const subtotal = giving({
  field,
  key: z.union([z.string(), z.boolean(), z.number(), z.null()]),
  count: z.int().positive(),
  seconds: z.int().nonnegative().optional(),
  elapsed: z.string().optional(),
})
export type Subtotal = Readonly<z.infer<typeof subtotal>>
