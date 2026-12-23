import { z } from 'zod'
import { localCell } from './sheet-address.ts'

const operand = z.union([
  z.number(),
  z.boolean(),
  z.null(),
  z.strictObject({
    error: z.enum([
      '#NULL!',
      '#DIV/0!',
      '#VALUE!',
      '#REF!',
      '#NAME?',
      '#NUM!',
      '#N/A',
      '#GETTING_DATA',
      '#SPILL!',
      '#CALC!',
      '#FIELD!',
      '#BLOCKED!',
      '#UNKNOWN!',
      '#BUSY!',
      '#CONNECT!',
    ]),
  }),
])
const at = z
  .string()
  .min(4)
  .max(80)
  .refine((place) => {
    const split = place.lastIndexOf('!')
    return split > 0 && localCell.safeParse(place.slice(split + 1)).success
  })
const step = z.discriminatedUnion('operation', [
  z.strictObject({ operation: z.literal('read'), at, result: operand }),
  z.strictObject({ operation: z.literal('value'), result: operand }),
  z.strictObject({ operation: z.enum(['positive', 'negate', 'percent']), input: operand, result: operand }),
  z.strictObject({
    operation: z.enum(['+', '-', '*', '/', '^', '=', '<>', '<', '<=', '>', '>=']),
    left: operand,
    right: operand,
    result: operand,
  }),
])
export const evaluation = z
  .discriminatedUnion('state', [
    z.strictObject({ state: z.literal('complete'), steps: z.array(step).min(1).max(64) }),
    z.strictObject({
      state: z.literal('unavailable'),
      reason: z.enum(['limit', 'restricted', 'not_current', 'unsupported', 'cycle']),
    }),
  ])
  .optional()
  .describe(
    'Inspect one cell to see direct inputs and arithmetic in calculation order, or the reason no explanation is available. Maximum 256 tokens and 64 steps.',
  )
