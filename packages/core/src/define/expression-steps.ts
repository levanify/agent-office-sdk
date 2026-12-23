import { z } from 'zod'
import { giving, word } from './action.ts'
import { localCell } from './sheet-address.ts'

const operand = z.union([
  z.number(),
  z.boolean(),
  z.null(),
  giving({
    error: word([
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
const step = z.union([
  giving({ operation: z.literal('read'), at, result: operand }),
  giving({ operation: z.literal('value'), result: operand }),
  giving({ operation: word(['positive', 'negate', 'percent']), input: operand, result: operand }),
  giving({
    operation: word(['+', '-', '*', '/', '^', '=', '<>', '<', '<=', '>', '>=']),
    left: operand,
    right: operand,
    result: operand,
  }),
])
export const evaluation = z
  .discriminatedUnion('state', [
    giving({ state: z.literal('complete'), steps: z.array(step).min(1).max(64) }),
    giving({
      state: z.literal('unavailable'),
      reason: word(['limit', 'restricted', 'not_current', 'unsupported', 'cycle']),
    }).refine((shown) => shown['steps'] === undefined, 'Steps come only with a complete explanation'),
  ])
  .optional()
  .describe(
    'Inspect one cell to see direct inputs and arithmetic in calculation order, or the reason no explanation is available. Maximum 256 tokens and 64 steps.',
  )
