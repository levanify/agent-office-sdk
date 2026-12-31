import { Schema } from 'effect'
import { oneBy, turnedInto } from '@office/core'
import { SheetId } from '../model/ids.ts'
import type { TraceStep } from '@office/draw'
const address = { sheet: SheetId, row: Schema.Int, column: Schema.Int, depth: Schema.Int } as const
const Pending = oneBy('kind', [
  Schema.Struct({ kind: Schema.Literal('cell'), ...address }),
  Schema.Struct({ kind: Schema.Literal('range'), ...address, toRow: Schema.Int, toColumn: Schema.Int }),
  Schema.Struct({ kind: Schema.Literal('pivot'), ...address, offset: Schema.Natural }),
  Schema.Struct({ kind: Schema.Literal('end'), id: Schema.String }),
])
export type Pending = typeof Pending.Type
const Step = turnedInto(
  Schema.Struct({
    place: Schema.String,
    pivotRow: Schema.optional(Schema.String),
    from: Schema.String,
    kind: Schema.optional(Schema.Literals(['linked', 'cited', 'no_source', 'calculated'])),
    value: Schema.optional(Schema.String),
    at: Schema.optional(Schema.String),
    link: Schema.optional(Schema.String),
    depth: Schema.optional(Schema.Int),
  }),
  ({ place, from, kind, depth, link, value, at, pivotRow }): TraceStep => ({
    place,
    from,
    ...(pivotRow === undefined ? {} : { pivotRow }),
    ...(kind === undefined ? {} : { kind }),
    ...(depth === undefined ? {} : { depth }),
    ...(link === undefined ? {} : { link }),
    ...(value === undefined ? {} : { value }),
    ...(at === undefined ? {} : { at }),
  }),
)
const Cursor = Schema.Struct({
  pending: Schema.Array(Pending),
  done: Schema.Array(Schema.String),
  way: Schema.Array(Schema.String),
  ready: Schema.Array(Step),
  root: Schema.Int,
})
export const readCursor = Schema.decodeUnknownSync(Schema.fromJsonString(Cursor))
