import { z } from 'zod'
import { giving, word } from './action.ts'

const colour = z.string().regex(/^#[0-9a-fA-F]{6}$/)
const edge = giving({
  width: z.number().positive(),
  colour,
  kind: z.string().optional(),
  space: z.number().optional(),
}).nullable()
const format = giving({
  width: z.number().positive(),
  columnWidths: z.array(z.number().positive()).nonempty(),
  fill: colour.nullable(),
  vertical: word(['top', 'middle', 'bottom']),
  alignment: word(['left', 'right', 'centre', 'justified', 'distributed']),
  borders: giving({ top: edge, bottom: edge, left: edge, right: edge }),
})
const fragment = giving({
  page: z.int().positive(),
  row: z.int().positive(),
  repeated: z.boolean(),
  x: z.number(),
  y: z.number(),
  width: z.number().nonnegative(),
  height: z.number().nonnegative(),
})
const flow = giving({
  row: z.string().min(1),
  headingRows: z.int().nonnegative(),
  rowsMayBreak: z.boolean(),
  fragments: z
    .array(fragment)
    .optional()
    .describe(
      'Physical page and row numbers begin at one. Repeated headings share the original cell ID. Positions and sizes are in points.',
    ),
})
export const documentCell = giving({
  expression: z
    .string()
    .min(2)
    .max(256)
    .regex(/^=[A-Za-z0-9 +*():./-]+$/)
    .optional()
    .describe('Live arithmetic field in this cell. The text is the displayed result.'),
  table: z.string().min(1),
  anchor: z.string().regex(/^[A-Z]+[1-9][0-9]*$/),
  rowSpan: z.int().positive(),
  columnSpan: z.int().positive(),
  format: format
    .optional()
    .describe('Resolved column widths in points, first paragraph alignment, fill and edge styles'),
  flow: flow
    .optional()
    .describe('Stable row ID, repeated header count, row break permission and available page fragments'),
}).describe(
  'Document table ID, upper left cell address and dimensions. Use the object ID as cells in mergeTableCells with merge false to split this cell.',
)
