import { Schema } from 'effect'
import { taking } from '@office/core'

export const At = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000))
export const CellAddress = At.annotate({ description: 'One cell, such as Revenue!C12' })
export const RangeAddress = At.annotate({
  description: 'Cells, such as Revenue!A1:F20, or whole rows or columns, such as Revenue!5:7 or Revenue!B:C',
})
export const SheetName = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
  description: 'The name of the sheet, such as Revenue',
})
export const As = Schema.String.check(Schema.isPattern(/^[A-Za-z_][\w.-]{0,60}$/)).annotate({
  description: 'A name for what this makes. Formulas in it, and later edits in the same batch, can say {name}',
})
export const CellValue = Schema.Union([
  Schema.Finite,
  Schema.String,
  Schema.Boolean,
  Schema.Null,
  taking({ kind: Schema.Literal('text'), text: Schema.String }),
  taking({ kind: Schema.Literal('date'), date: Schema.String }),
  taking({ kind: Schema.Literal('dateTime'), dateTime: Schema.String }),
  taking({ kind: Schema.Literal('time'), time: Schema.String }),
  taking({ kind: Schema.Literal('skip') }),
])
export type CellValue = typeof CellValue.Type
export const Values = Schema.Array(Schema.Array(CellValue)).annotate({
  description:
    'Rows of cells. A number, text, true or false. Text that starts with = is a formula. null clears a cell. A number keeps 15 digits, so send a card or account number as text. Or say what it is: {"kind":"text","text":"=A1"}, {"kind":"date","date":"2026-12-31"}, {"kind":"dateTime","dateTime":"2026-12-31T14:30"}, {"kind":"time","time":"14:30"}, {"kind":"skip"}',
})
export const LinksMayGo = Schema.optional(
  Schema.Boolean.annotate({
    description:
      'Say true if a linked number or a source in these cells may go. Not needed where citeSource or linkTo behind this edit, in the same call, names the new source',
  }),
)
export const OldIsFine = Schema.optional(
  Schema.Boolean.annotate({
    description:
      'Say true only when a person has confirmed that numbers which are out of date, or may be old, may be kept',
  }),
)
