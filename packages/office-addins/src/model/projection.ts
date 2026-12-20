import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { advanced, type Plot } from './advanced.ts'
import { identity } from './source.ts'
import type { Selection } from './selection.ts'

export const bounds = z.strictObject({
  left: z.number().nonnegative(), top: z.number().nonnegative(), width: z.number().positive(), height: z.number().positive(),
}).readonly()
export type Bounds = z.infer<typeof bounds>
const request = z.strictObject({
  chart: identity, request: identity, expected: z.int().nonnegative(), kind: z.enum(['bridge', 'reverse', 'units', 'percent', 'gantt']),
  anchor: z.number(), strategy: z.enum(['image', 'group']), bounds,
})
const model = request.extend({
  sheet: z.string().min(1), cells: z.array(z.array(z.union([z.number(), z.string()])).readonly()).readonly(),
}).readonly()
const owned = z.strictObject({ object: z.string().min(1), model }).readonly()
export const journal = z.strictObject({ version: z.literal(1), current: owned.nullable(), pending: identity.nullable() }).readonly()
export type Journal = z.infer<typeof journal>
export type Model = z.infer<typeof model>
export type Owned = z.infer<typeof owned>
export interface Projection {
  readonly object: string
  readonly revision: number
  readonly plot: Plot
  readonly model: Model
  readonly interrupted: boolean
}

export function projectModel(input: unknown, preview: Selection) {
  const parsed = request.safeParse(input)
  if (!parsed.success) return refuse('invalid', 'Check the chart ID, revision, bounds and output strategy.')
  const cells = preview.rows.map((row) => row.map((cell) => cell.kind === 'number' || cell.kind === 'text' ? cell.value : null))
  const source = model.safeParse({ ...parsed.data, sheet: preview.sheetId, cells })
  if (!source.success) return refuse('invalid', 'Select labeled numeric rows without blanks or errors.')
  const definition = source.data
  if (JSON.stringify(definition).length > 30000) return refuse('unsupported', 'Choose a smaller chart for workbook settings.')
  const plot = advanced(definition.kind, definition.cells, definition.anchor)
  return isRefusal(plot) ? plot : { definition, plot }
}

export function recovered(record: Journal): Projection | Refusal {
  if (!record.current) return refuse('deleted', 'There is no complete chart to reopen.')
  const { object, model } = record.current
  const plot = advanced(model.kind, model.cells, model.anchor)
  return isRefusal(plot) ? plot : frozen({ object, model, revision: model.expected + 1, interrupted: record.pending !== null, plot })
}
