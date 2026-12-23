import { z } from 'zod'
import { giving } from './action.ts'

export function tableFieldOf(id: z.ZodString) {
  return giving({
    id,
    label: z.string(),
    kind: z.string(),
    required: z.boolean(),
    precision: z.int().nonnegative().optional(),
    unit: z.string().optional(),
    currency: z.string().optional(),
    symbology: z.literal('ean13').optional(),
    maximum: z.int().positive().optional(),
    multiple: z.boolean().optional(),
    options: z
      .array(giving({ id, label: z.string() }))
      .readonly()
      .optional(),
  })
}
