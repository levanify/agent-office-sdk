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
  link: giving({
    target: z.int().positive(),
    bounds: z
      .array(z.number().nonnegative())
      .length(4)
      .refine((values) => (values[2] ?? 0) > 0 && (values[3] ?? 0) > 0)
      .readonly(),
  })
    .optional()
    .describe('Page destination and visible left, top, width and height in displayed points'),
  bookmark: giving({ title: z.string().min(1).max(200), depth: z.int().min(0).max(15) })
    .optional()
    .describe('Bookmark title and zero-based outline depth, in reading order'),
  match: giving({
    text: z.string().min(1).max(256),
    quads: z.array(z.array(z.number()).length(8).readonly()).min(1).max(256).readonly(),
  })
    .optional()
    .describe('Visible matched text and one quadrilateral per glyph in displayed PDF page points'),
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
export type PdfReply = Readonly<z.infer<typeof pdfReply>>
