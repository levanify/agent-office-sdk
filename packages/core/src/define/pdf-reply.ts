import { z } from 'zod'
import { giving } from './action.ts'

const imagePosition = giving({
  id: z
    .string()
    .max(64)
    .regex(/^i_[0-9A-Za-z]+$/),
  angle: z.number().nonnegative().lt(360),
  matrix: z.array(z.number()).length(6).readonly(),
})
export const pdfReply = giving({
  images: z
    .array(imagePosition)
    .max(128)
    .readonly()
    .optional()
    .describe('Managed picture ID, local clockwise angle and unit square to page drawing matrix in painting order'),
  page: z.int().positive(),
  width: z.number().positive(),
  height: z.number().positive(),
  matrix: z.array(z.number()).length(6).readonly(),
  warnings: z.array(z.string()).readonly(),
})
