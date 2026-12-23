import { z } from 'zod'
import { Amount, UserText, lastingText, listOf, record, type LastingTextOf, type LastingTextSchema } from '@office/core'
import { ColumnKey, Index, RowKey, SheetId } from './ids.ts'
import { FixedColour } from './style.ts'

export const errorCodes = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#BUSY!',
  '#CONNECT!',
] as const
export type ErrorCode = (typeof errorCodes)[number]
export const errorsInFiles: ReadonlySet<ErrorCode> = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
])
export const ErrorValue = record({ error: z.enum(errorCodes) })
export type ErrorValue = z.infer<typeof ErrorValue>
export const Scalar = z.union([Amount, UserText, z.boolean(), z.null(), ErrorValue])
export type Scalar = number | string | boolean | null | ErrorValue

export const CellPicture = record({ part: UserText, about: UserText })
export type CellPicture = z.infer<typeof CellPicture>
export const PictureContent = record({ error: z.literal('#VALUE!'), picture: CellPicture })
export type PictureContent = z.infer<typeof PictureContent>
export const Typed = z.union([Amount, UserText, z.boolean(), z.null(), ErrorValue, PictureContent])
export type Typed = Scalar | PictureContent

export const Area = record({ fromRow: RowKey, fromColumn: ColumnKey, toRow: RowKey, toColumn: ColumnKey })
export type Area = z.infer<typeof Area>
export const SheetArea = record({ sheet: SheetId, area: Area })
export type SheetArea = z.infer<typeof SheetArea>

export interface Reference {
  readonly sheet: SheetId | undefined
  readonly lastSheet: SheetId | undefined
  readonly shape: 'cell' | 'range' | 'rows' | 'columns'
  readonly area: Area
  readonly fixed: {
    readonly fromRow: boolean
    readonly fromColumn: boolean
    readonly toRow: boolean
    readonly toColumn: boolean
  }
}
export type FormulaPart = string | Reference

export const LastingFormula: LastingTextSchema<'LastingFormula'> = lastingText('LastingFormula', 100_000)
export type LastingFormula = LastingTextOf<'LastingFormula'>
export const formulaKinds = ['plain', 'array', 'dynamic', 'data_table'] as const

export interface Formula {
  readonly kind: (typeof formulaKinds)[number]
  readonly parts: readonly FormulaPart[]
  readonly area: Area | undefined
}
export const StoredFormula = record({ kind: z.enum(formulaKinds), text: LastingFormula, area: Area.optional() })
export type StoredFormula = z.infer<typeof StoredFormula>

export const Result = z.discriminatedUnion('state', [
  record({ state: z.literal('calculated'), value: Scalar }),
  record({ state: z.literal('saved'), value: Scalar }),
  record({ state: z.literal('may_be_old'), lastKnown: Scalar }),
  record({ state: z.literal('out_of_date'), lastKnown: Scalar }),
  record({ state: z.literal('missing') }),
])
export type Result =
  | { readonly state: 'calculated' | 'saved'; readonly value: Scalar }
  | { readonly state: 'may_be_old' | 'out_of_date'; readonly lastKnown: Scalar }
  | { readonly state: 'missing' }

export const FontChange = record({
  name: UserText.optional(),
  size: Amount.optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  strike: z.boolean().optional(),
  underline: z.enum(['none', 'single', 'double']).optional(),
  colour: FixedColour.optional(),
  raised: z.enum(['none', 'superscript', 'subscript']).optional(),
})
export type FontChange = z.infer<typeof FontChange>
export const RichText = listOf(record({ text: UserText, font: FontChange.optional() }))
export type RichText = z.infer<typeof RichText>

export interface Cell {
  readonly typed: Typed
  readonly rich: RichText | undefined
  readonly formula: Formula | undefined
  readonly result: Result | undefined
  readonly spilledFrom: { readonly row: RowKey; readonly column: ColumnKey } | undefined
  readonly style: number
}
export const StoredCell = record({
  row: RowKey,
  column: ColumnKey,
  style: Index,
  typed: Typed.optional(),
  rich: RichText.optional(),
  formula: StoredFormula.optional(),
  result: Result.optional(),
})
export type StoredCell = z.infer<typeof StoredCell>

export type Doubt = Exclude<Result['state'], 'calculated' | 'saved'>
export const doubtWords: Readonly<Record<Doubt, string>> = {
  may_be_old: 'may be old',
  out_of_date: 'out of date',
  missing: 'missing',
}
export const isError = (value: Scalar): boolean => typeof value === 'object' && value !== null
const unreadable = { error: '#VALUE!' } as const
const held = (typed: Typed): CellPicture | undefined =>
  typeof typed === 'object' && typed !== null && 'picture' in typed ? typed.picture : undefined
export const pictureIn = (cell: Pick<Cell, 'typed' | 'result'> | undefined): CellPicture | undefined =>
  cell === undefined || cell.result !== undefined ? undefined : held(cell.typed)
export const shownValue = (cell: Pick<Cell, 'typed' | 'result'> | undefined): Scalar => {
  if (cell === undefined) return null
  if (cell.result === undefined) return held(cell.typed) === undefined ? cell.typed : unreadable
  switch (cell.result.state) {
    case 'calculated':
    case 'saved':
      return cell.result.value
    case 'may_be_old':
    case 'out_of_date':
      return cell.result.lastKnown
    case 'missing':
      return null
  }
}
