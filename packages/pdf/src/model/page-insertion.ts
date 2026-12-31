import { taking, Amount, record } from '@office/core'
import { Schema } from 'effect'
import { Target } from './outline.ts'

const side = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(14400))
const rotation = Schema.Literals([0, 90, 180, 270])
const fields = record({
  after: Schema.NullOr(Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/))),
  size: taking({ width: side, height: side }),
  rotation,
})
export const Insertion = fields
export const PageCommand = taking({ ...fields.fields, edit: Schema.Literal('insertPage') })
export const InsertPage = record({ ...fields.fields, revision: Schema.Natural })
export type InsertPage = typeof InsertPage.Encoded
export const PageUpdate = record({
  id: Target,
  after: Schema.NullOr(Target),
  width: side.pipe(Schema.decodeTo(Amount)),
  height: side.pipe(Schema.decodeTo(Amount)),
  rotation: Schema.Int.check(
    Schema.isGreaterThanOrEqualTo(0),
    Schema.isLessThanOrEqualTo(270),
    Schema.isMultipleOf(90),
  ).pipe(Schema.decodeTo(Amount)),
  append: Schema.Boolean,
})
export type PageUpdate = typeof PageUpdate.Type
export interface PageOrder {
  readonly targets: readonly PageUpdate['id'][]
  readonly next: PageUpdate['id']
  readonly supports: (change: PageUpdate) => boolean
  readonly apply: (change: PageUpdate) => void
}
export interface PageState {
  readonly pageOrder?: PageOrder
}
