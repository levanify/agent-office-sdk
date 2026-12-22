import { z } from 'zod'
import { giving } from './action.ts'

export const documentCell = giving({
  table: z.string().min(1),
  anchor: z.string().regex(/^[A-Z]+[1-9][0-9]*$/),
  rowSpan: z.int().positive(),
  columnSpan: z.int().positive(),
}).describe(
  'Document table ID, upper left cell address and dimensions. Use the object ID as cells in mergeTableCells with merge false to split this cell.',
)
