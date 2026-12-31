import { LinkedNumber } from '@office/draw'
import { Schema } from 'effect'
import { taking, byDefault } from '@office/core'
import { ColourInput, LineInput, ParagraphStyleInput, TextStyleInput } from './style-input.ts'

const text = Schema.String.check(Schema.isMaxLength(200_000))
export const RunInput = Schema.Union([
  taking({
    text,
    style: Schema.optional(TextStyleInput),
    named: Schema.optional(Schema.String.check(Schema.isMaxLength(200)).annotate({ description: 'A character style' })),
    link: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4_000))),
  }),
  taking({ linked: LinkedNumber, style: Schema.optional(TextStyleInput) }),
  taking({
    field: Schema.Literals(['page', 'pages', 'section pages']).annotate({
      description: 'The number of the page, or how many there are',
    }),
    style: Schema.optional(TextStyleInput),
  }),
])
export type RunInput = typeof RunInput.Type
export const Words = Schema.Union([
  text.annotate({ description: 'A new line begins a paragraph' }),
  Schema.Array(RunInput).check(Schema.isMinLength(1), Schema.isMaxLength(2_000)),
])
export type Words = typeof Words.Type
export const ParagraphInput = taking({
  paragraph: Words,
  named: Schema.optional(
    Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
      description: 'A named style, such as "Heading 1", "Quote" or "Title"',
    }),
  ),
  style: Schema.optional(ParagraphStyleInput),
  text: Schema.optional(TextStyleInput),
})
export type ParagraphInput = typeof ParagraphInput.Type
export const CellLook = taking({
  style: Schema.optional(TextStyleInput),
  paragraph: Schema.optional(
    taking({
      align: ParagraphStyleInput.fields.align,
      spaceBefore: ParagraphStyleInput.fields.spaceBefore,
      spaceAfter: ParagraphStyleInput.fields.spaceAfter,
      lineSpacing: ParagraphStyleInput.fields.lineSpacing,
      indent: ParagraphStyleInput.fields.indent,
    }),
  ),
  named: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))),
  fill: Schema.optional(Schema.NullOr(ColourInput)),
  borders: Schema.optional(
    taking({
      top: Schema.optional(LineInput),
      bottom: Schema.optional(LineInput),
      left: Schema.optional(LineInput),
      right: Schema.optional(LineInput),
    }),
  ),
  vertical: Schema.optional(Schema.Literals(['top', 'middle', 'bottom'])),
})
export type CellLook = typeof CellLook.Type
const CellWords = taking({ text: Schema.optional(Words), ...CellLook.fields })
export type CellWords = typeof CellWords.Type
export const CellInput = Schema.Union([text, taking({ linked: LinkedNumber }), CellWords])
export type CellInput = typeof CellInput.Type
export const cellWords = (input: CellInput): CellWords =>
  typeof input === 'string' ? { text: input } : 'linked' in input ? { text: [input] } : input
export const TableOptions = taking({
  columnWidths: Schema.optional(
    Schema.Array(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(4), Schema.isLessThanOrEqualTo(1_584)))
      .check(Schema.isMaxLength(63))
      .annotate({ description: 'Points. Left out, they follow the text' }),
  ),
  headingRows: byDefault(
    Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(20)),
    1,
  ).annotate({ description: 'How many rows from the top repeat on each page' }),
  totalRow: byDefault(Schema.Boolean, false).annotate({ description: 'The last row is a total' }),
  style: Schema.optional(
    Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
      description: 'A table style of this document',
    }),
  ),
  align: Schema.optional(Schema.Literals(['left', 'centre', 'right'])),
})
export const TableInput = taking({
  content: Schema.Array(Schema.Array(CellInput).check(Schema.isMinLength(1), Schema.isMaxLength(63))).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(5_000),
  ),
  ...TableOptions.fields,
})
export type TableInput = typeof TableInput.Type
export const PictureInput = taking({
  upload: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(400)),
  description: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
    description: 'What it shows, for people who cannot see it',
  }),
  width: Schema.optional(
    Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1_584)).annotate({
      description: 'Points',
    }),
  ),
  height: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1_584))),
  align: Schema.optional(Schema.Literals(['left', 'centre', 'right'])),
})
export type PictureInput = typeof PictureInput.Type
export const BlockInput = Schema.Union([
  ParagraphInput,
  taking({ table: TableInput }),
  taking({ picture: PictureInput }),
])
export type BlockInput = typeof BlockInput.Type
