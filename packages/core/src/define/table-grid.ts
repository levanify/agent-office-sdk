import { cellAppearance } from './cell-appearance.ts'
import { z } from 'zod'
import { giving } from './action.ts'

const dimension = z.number().nonnegative()
const id = z.string().min(1)
export const tableGrid = giving({
  rows: z.array(giving({ id, height: dimension })).describe('Stable row IDs and saved heights in points'),
  columns: z.array(giving({ id, width: dimension })).describe('Stable column IDs and saved widths in points'),
  spans: z
    .array(z.string().regex(/^[A-Z]+[1-9][0-9]*:[A-Z]+[1-9][0-9]*$/))
    .describe('Merged rectangles in A1 notation'),
}).optional()
export const tableCell = giving({
  appearance: cellAppearance.optional(),
  owner: z.string().regex(/^[A-Z]+[1-9][0-9]*$/),
  covered: z.boolean(),
  rowSpan: z.number().int().positive(),
  columnSpan: z.number().int().positive(),
}).optional()
