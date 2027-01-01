import { taking, readAs, frozen, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import type { Selection } from './selection.ts'

export const identity = Schema.String.check(Schema.isPattern(/^[a-zA-Z0-9_-]{1,80}$/))
const field = Schema.String.check(
  Schema.isMinLength(1),
  Schema.isMaxLength(255),
  Schema.makeFilter((name) => name.trim().length > 0),
)
export const target = taking({ instance: identity, chart: identity, binding: identity })
export const source = taking({
  ...target.fields,
  key: field,
  values: Schema.Array(field).check(Schema.isMinLength(1), Schema.isMaxLength(255)),
})
export const definition = taking({
  ...source.fields,
  schema: Schema.Literal(1),
  revision: Schema.Literal(1),
  sheet: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
})
export type Definition = typeof definition.Type
const request = taking({
  ...source.fields,
  restore: Schema.optional(taking({ sheet: field, row: Schema.Natural, column: Schema.Natural })),
})
export type Source = Readonly<typeof request.Type>
export type Target = Readonly<typeof target.Type>
export interface Mapped {
  readonly snapshot: Selection
  readonly definition: Definition
  readonly keys: readonly (string | number)[]
  readonly keyColumn: number
  readonly valueColumns: readonly number[]
}

export function cloned(
  original: Definition,
  copy: Target,
): { readonly prior: Definition; readonly source: Source } | Refusal {
  const before = readAs(definition, original),
    next = readAs(target, copy)
  if (
    Result.isFailure(before) ||
    Result.isFailure(next) ||
    original.chart === copy.chart ||
    original.binding === copy.binding
  )
    return refuse('invalid', 'Choose new chart and binding IDs for the copy.')
  return { prior: before.success, source: { ...next.success, key: before.success.key, values: before.success.values } }
}

export function resolveSource(input: Source, snapshot: Selection): Definition | Refusal {
  const parsed = readAs(request, input)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Check the source IDs and column roles.')
  const { restore, ...roles } = parsed.success
  if (
    restore &&
    (restore.sheet !== snapshot.sheetId || restore.row !== snapshot.row || restore.column !== snapshot.column)
  )
    return refuse('changed_since', 'Select the original source to restore this mapping.')
  const result = readAs(definition, { ...roles, schema: 1, revision: 1, sheet: snapshot.sheetId })
  return Result.isSuccess(result) ? result.success : refuse('invalid', 'Check the worksheet ID.')
}

export function mapSource(saved: Definition, snapshot: Selection): Mapped | Refusal {
  const changed = refuse('changed_since', 'Remap the worksheet and columns before refreshing.')
  if (saved.sheet !== snapshot.sheetId) return changed
  const [headers, ...data] = snapshot.rows
  if (!headers || data.length === 0) return refuse('invalid', 'Select a header and at least one data row.')
  const indices = new Map<string, number>()
  for (const [index, cell] of headers.entries()) {
    if (cell.kind !== 'text' || cell.value.trim() === '' || indices.has(cell.value)) return changed
    indices.set(cell.value, index)
  }
  const keyColumn = indices.get(saved.key)
  const valueColumns = saved.values.map((field) => indices.get(field) ?? -1)
  if (keyColumn === undefined || valueColumns.includes(-1)) return changed
  if (new Set([keyColumn, ...valueColumns]).size !== valueColumns.length + 1)
    return refuse('invalid', 'Choose different key and value columns.')
  const keys = new Set<string | number>()
  for (const row of data) {
    const cell = row[keyColumn]
    if (
      !cell ||
      !(cell.kind === 'number' || (cell.kind === 'text' && cell.value.trim() !== '')) ||
      keys.has(cell.value)
    )
      return refuse('invalid', 'Choose a unique nonempty row key.')
    keys.add(cell.value)
  }
  return frozen({ definition: saved, snapshot, keys: [...keys], keyColumn, valueColumns })
}
