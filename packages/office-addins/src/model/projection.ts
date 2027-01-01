import { taking, readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { advanced, type Plot } from './advanced.ts'
import { identity } from './source.ts'
import type { Selection } from './selection.ts'

export const bounds = taking({
  left: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
  top: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
  width: Schema.Finite.check(Schema.isGreaterThan(0)),
  height: Schema.Finite.check(Schema.isGreaterThan(0)),
})
export type Bounds = typeof bounds.Type
const location = taking({ chart: identity, request: identity, strategy: Schema.Literals(['image', 'group']), bounds })
const request = taking({
  ...location.fields,
  expected: Schema.Natural,
  kind: Schema.Literals(['bridge', 'reverse', 'units', 'percent', 'gantt']),
  anchor: Schema.Finite,
})
const model = taking({
  ...request.fields,
  sheet: Schema.String.check(Schema.isMinLength(1)),
  cells: Schema.Array(Schema.Array(Schema.Union([Schema.Finite, Schema.String]))),
})
export const projectionId = Schema.String.check(Schema.isMinLength(1))
export const memberIds = Schema.optional(
  Schema.Array(projectionId).check(
    Schema.isMinLength(2),
    Schema.isMaxLength(10000),
    Schema.makeFilter((ids) => new Set(ids).size === ids.length),
  ),
)
const owned = taking({ object: projectionId, model, members: memberIds })
const placement = taking({ ...location.fields, sheet: Schema.String.check(Schema.isMinLength(1)) })
const candidate = taking({ object: projectionId, model: placement, members: memberIds })
export type Placement = typeof candidate.Type
export const journal = taking({
  version: Schema.Literal(1),
  current: Schema.NullOr(owned),
  pending: Schema.NullOr(identity),
  staged: Schema.optional(candidate),
  retiring: Schema.optional(candidate),
}).check(
  Schema.makeFilter(({ current, pending, staged, retiring }) => {
    if (retiring)
      return (
        !staged &&
        current !== null &&
        pending === current.model.request &&
        retiring.object !== current.object &&
        retiring.model.request !== pending
      )
    return staged === undefined || (staged.model.request === pending && staged.object !== current?.object)
  }),
)
export type Journal = typeof journal.Type
export type Model = typeof model.Type
export function placementOf({ object, model, members }: typeof owned.Type): Placement {
  const { chart, sheet, strategy, bounds, request } = model
  return { object, members, model: { chart, sheet, strategy, bounds, request } }
}

export interface Projection {
  readonly object: string
  readonly revision: number
  readonly plot: Plot
  readonly model: Model
  readonly interrupted: boolean
  readonly membership?: 'verified' | 'unverified'
}

export function projectModel(input: unknown, preview: Selection) {
  const parsed = readAs(request, input)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Check the chart ID, revision, bounds and output strategy.')
  const cells = preview.rows.map((row) =>
    row.map((cell) => (cell.kind === 'number' || cell.kind === 'text' ? cell.value : null)),
  )
  const source = readAs(model, { ...parsed.success, sheet: preview.sheetId, cells })
  if (Result.isFailure(source)) return refuse('invalid', 'Select labeled numeric rows without blanks or errors.')
  const definition = source.success
  if (JSON.stringify(definition).length > 30000)
    return refuse('unsupported', 'Choose a smaller chart for workbook settings.')
  const plot = advanced(definition.kind, definition.cells, definition.anchor)
  return isRefusal(plot) ? plot : { definition, plot }
}

export function recovered(record: Journal): Projection | Refusal {
  if (!record.current) return refuse('deleted', 'There is no complete chart to reopen.')
  const { object, model } = record.current
  const plot = advanced(model.kind, model.cells, model.anchor)
  if (isRefusal(plot)) return plot
  const result = { object, model, revision: model.expected + 1, interrupted: record.pending !== null, plot }
  if (model.strategy === 'image') return frozen(result)
  return frozen({ ...result, membership: record.current.members ? 'verified' : 'unverified' })
}
