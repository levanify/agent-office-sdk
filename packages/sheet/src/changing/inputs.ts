import { z } from 'zod'

export const At = z.string().min(1).max(2_000)
export const CellAddress = At.describe('One cell, such as Revenue!C12')
export const RangeAddress = At.describe('Cells, such as Revenue!A1:F20, or whole rows or columns, such as Revenue!5:7 or Revenue!B:C')
export const SheetName = z.string().min(1).max(200).describe('The name of the sheet, such as Revenue')
export const As = z.string().regex(/^[A-Za-z_][\w.-]{0,60}$/).describe('A name for what this makes. Formulas in it, and later edits in the same batch, can say {name}')
export const CellValue = z.union([
  z.number(), z.string(), z.boolean(), z.null(),
  z.strictObject({ kind: z.literal('text'), text: z.string() }), z.strictObject({ kind: z.literal('date'), date: z.string() }),
  z.strictObject({ kind: z.literal('dateTime'), dateTime: z.string() }), z.strictObject({ kind: z.literal('time'), time: z.string() }), z.strictObject({ kind: z.literal('skip') }),
])
export type CellValue = z.infer<typeof CellValue>
export const Values = z.array(z.array(CellValue)).describe('Rows of cells. A number, text, true or false. Text that starts with = is a formula. null clears a cell. A number keeps 15 digits, so send a card or account number as text. Or say what it is: {"kind":"text","text":"=A1"}, {"kind":"date","date":"2026-12-31"}, {"kind":"dateTime","dateTime":"2026-12-31T14:30"}, {"kind":"time","time":"14:30"}, {"kind":"skip"}')
export const LinksMayGo = z.boolean().optional().describe('Say true if a linked number or a source in these cells may go. Not needed where citeSource or linkTo behind this edit, in the same call, names the new source')
export const OldIsFine = z.boolean().optional().describe('Say true only when a person has confirmed that numbers which are out of date, or may be old, may be kept')
