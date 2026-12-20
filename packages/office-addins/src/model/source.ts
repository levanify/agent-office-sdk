import { frozen, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import type { Selection } from './selection.ts'

export const identity = z.string().regex(/^[a-zA-Z0-9_-]{1,80}$/)
const field = z.string().min(1).max(255).refine((name) => name.trim().length > 0)
export const target = z.strictObject({ instance: identity, chart: identity, binding: identity })
export const source = target.extend({ key: field, values: z.array(field).min(1).max(255).readonly() })
export const definition = source.extend({ schema: z.literal(1), revision: z.literal(1), sheet: z.string().min(1).max(255) }).readonly()
export type Definition = z.infer<typeof definition>
const request = source.extend({ restore: z.strictObject({ sheet: field, row: z.int().nonnegative(), column: z.int().nonnegative() }).readonly().optional() })
export type Source = Readonly<z.infer<typeof request>>
export type Target = Readonly<z.infer<typeof target>>
export interface Mapped {
  readonly snapshot: Selection
  readonly definition: Definition
  readonly keys: readonly (string | number)[]
  readonly keyColumn: number
  readonly valueColumns: readonly number[]
}

export function cloned(original: Definition, copy: Target): { readonly prior: Definition; readonly source: Source } | Refusal {
  const before = definition.safeParse(original), next = target.safeParse(copy)
  if (!before.success || !next.success || original.chart === copy.chart || original.binding === copy.binding) return refuse('invalid', 'Choose new chart and binding IDs for the copy.')
  return { prior: before.data, source: { ...next.data, key: before.data.key, values: before.data.values } }
}

export function resolveSource(input: Source, snapshot: Selection): Definition | Refusal {
  const parsed = request.safeParse(input)
  if (!parsed.success) return refuse('invalid', 'Check the source IDs and column roles.')
  const { restore, ...roles } = parsed.data
  if (restore && (restore.sheet !== snapshot.sheetId || restore.row !== snapshot.row || restore.column !== snapshot.column)) return refuse('changed_since', 'Select the original source to restore this mapping.')
  const result = definition.safeParse({ ...roles, schema: 1, revision: 1, sheet: snapshot.sheetId })
  return result.success ? result.data : refuse('invalid', 'Check the worksheet ID.')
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
  if (new Set([keyColumn, ...valueColumns]).size !== valueColumns.length + 1) return refuse('invalid', 'Choose different key and value columns.')
  const keys = new Set<string | number>()
  for (const row of data) {
    const cell = row[keyColumn]
    if (!cell || !(cell.kind === 'number' || cell.kind === 'text' && cell.value.trim() !== '') || keys.has(cell.value)) return refuse('invalid', 'Choose a unique nonempty row key.')
    keys.add(cell.value)
  }
  return frozen({ definition: saved, snapshot, keys: [...keys], keyColumn, valueColumns })
}
