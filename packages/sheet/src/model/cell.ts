import { Schema } from 'effect'
import {
  oneBy,
  Amount,
  UserText,
  lastingText,
  listOf,
  record,
  type LastingTextOf,
  type LastingTextSchema,
} from '@office/core'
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
export const ErrorValue = record({ error: Schema.Literals(errorCodes) })
export type ErrorValue = typeof ErrorValue.Type
export const Scalar = Schema.Union([Amount, UserText, Schema.Boolean, Schema.Null, ErrorValue])
export type Scalar = number | string | boolean | null | ErrorValue

export const CellPicture = record({ part: UserText, about: UserText })
export type CellPicture = typeof CellPicture.Type
export const PictureContent = record({ error: Schema.Literal('#VALUE!'), picture: CellPicture })
export type PictureContent = typeof PictureContent.Type
export const Typed = Schema.Union([Amount, UserText, Schema.Boolean, Schema.Null, ErrorValue, PictureContent])
export type Typed = Scalar | PictureContent

export const Area = record({ fromRow: RowKey, fromColumn: ColumnKey, toRow: RowKey, toColumn: ColumnKey })
export type Area = typeof Area.Type
export const SheetArea = record({ sheet: SheetId, area: Area })
export type SheetArea = typeof SheetArea.Type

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
export const StoredFormula = record({
  kind: Schema.Literals(formulaKinds),
  text: LastingFormula,
  area: Schema.optional(Area),
})
export type StoredFormula = typeof StoredFormula.Type

export const Result = oneBy('state', [
  record({ state: Schema.Literal('calculated'), value: Scalar }),
  record({ state: Schema.Literal('saved'), value: Scalar }),
  record({ state: Schema.Literal('may_be_old'), lastKnown: Scalar }),
  record({ state: Schema.Literal('out_of_date'), lastKnown: Scalar }),
  record({ state: Schema.Literal('missing') }),
])
export type Result =
  | { readonly state: 'calculated' | 'saved'; readonly value: Scalar }
  | { readonly state: 'may_be_old' | 'out_of_date'; readonly lastKnown: Scalar }
  | { readonly state: 'missing' }

export const FontChange = record({
  name: Schema.optional(UserText),
  size: Schema.optional(Amount),
  bold: Schema.optional(Schema.Boolean),
  italic: Schema.optional(Schema.Boolean),
  strike: Schema.optional(Schema.Boolean),
  underline: Schema.optional(Schema.Literals(['none', 'single', 'double'])),
  colour: Schema.optional(FixedColour),
  raised: Schema.optional(Schema.Literals(['none', 'superscript', 'subscript'])),
})
export type FontChange = typeof FontChange.Type
export const RichText = listOf(record({ text: UserText, font: Schema.optional(FontChange) }))
export type RichText = typeof RichText.Type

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
  typed: Schema.optional(Typed),
  rich: Schema.optional(RichText),
  formula: Schema.optional(StoredFormula),
  result: Schema.optional(Result),
})
export type StoredCell = typeof StoredCell.Type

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
