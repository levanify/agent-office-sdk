import { LinkedNumber } from '@office/draw'
import { z } from 'zod'
import { ColourInput, LineInput, ParagraphStyleInput, TextStyleInput } from './style-input.ts'

const text = z.string().max(200_000)
export const RunInput = z.union([
  z.strictObject({
    text,
    style: TextStyleInput.optional(),
    named: z.string().max(200).optional().describe('A character style'),
    link: z.string().min(1).max(4_000).optional(),
  }),
  z.strictObject({ linked: LinkedNumber, style: TextStyleInput.optional() }),
  z.strictObject({
    field: z.enum(['page', 'pages', 'section pages']).describe('The number of the page, or how many there are'),
    style: TextStyleInput.optional(),
  }),
])
export type RunInput = z.infer<typeof RunInput>
export const Words = z.union([text.describe('A new line begins a paragraph'), z.array(RunInput).min(1).max(2_000)])
export type Words = z.infer<typeof Words>
export const ParagraphInput = z.strictObject({
  paragraph: Words,
  named: z.string().min(1).max(200).optional().describe('A named style, such as "Heading 1", "Quote" or "Title"'),
  style: ParagraphStyleInput.optional(),
  text: TextStyleInput.optional(),
})
export type ParagraphInput = z.infer<typeof ParagraphInput>
export const CellLook = z.strictObject({
  style: TextStyleInput.optional(),
  paragraph: z
    .strictObject({
      align: ParagraphStyleInput.shape.align,
      spaceBefore: ParagraphStyleInput.shape.spaceBefore,
      spaceAfter: ParagraphStyleInput.shape.spaceAfter,
      lineSpacing: ParagraphStyleInput.shape.lineSpacing,
      indent: ParagraphStyleInput.shape.indent,
    })
    .optional(),
  named: z.string().min(1).max(200).optional(),
  fill: ColourInput.nullable().optional(),
  borders: z
    .strictObject({
      top: LineInput.optional(),
      bottom: LineInput.optional(),
      left: LineInput.optional(),
      right: LineInput.optional(),
    })
    .optional(),
  vertical: z.enum(['top', 'middle', 'bottom']).optional(),
})
export type CellLook = z.infer<typeof CellLook>
const CellWords = z.strictObject({ text: Words.optional(), ...CellLook.shape })
export type CellWords = z.infer<typeof CellWords>
export const CellInput = z.union([text, z.strictObject({ linked: LinkedNumber }), CellWords])
export type CellInput = z.infer<typeof CellInput>
export const cellWords = (input: CellInput): CellWords =>
  typeof input === 'string' ? { text: input } : 'linked' in input ? { text: [input] } : input
export const TableOptions = z.strictObject({
  columnWidths: z
    .array(z.number().min(4).max(1_584))
    .max(63)
    .optional()
    .describe('Points. Left out, they follow the text'),
  headingRows: z.int().min(0).max(20).default(1).describe('How many rows from the top repeat on each page'),
  totalRow: z.boolean().default(false).describe('The last row is a total'),
  style: z.string().min(1).max(200).optional().describe('A table style of this document'),
  align: z.enum(['left', 'centre', 'right']).optional(),
})
export const TableInput = z.strictObject({
  content: z.array(z.array(CellInput).min(1).max(63)).min(1).max(5_000),
  ...TableOptions.shape,
})
export type TableInput = z.infer<typeof TableInput>
export const PictureInput = z.strictObject({
  upload: z.string().min(1).max(400),
  description: z.string().min(1).max(2_000).describe('What it shows, for people who cannot see it'),
  width: z.number().min(1).max(1_584).optional().describe('Points'),
  height: z.number().min(1).max(1_584).optional(),
  align: z.enum(['left', 'centre', 'right']).optional(),
})
export type PictureInput = z.infer<typeof PictureInput>
export const BlockInput = z.union([
  ParagraphInput,
  z.strictObject({ table: TableInput }),
  z.strictObject({ picture: PictureInput }),
])
export type BlockInput = z.infer<typeof BlockInput>
