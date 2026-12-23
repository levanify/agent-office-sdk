import type { ReactNode } from 'react'
import type { EditCommand } from '@office/core'
import { z } from 'zod'
import type { createTable } from '../edits/scalars/create-table.ts'

export type Field = EditCommand<typeof createTable>['fields'][number]
export const simple = ['text', 'email', 'phone', 'url'] as const
const extended = ['decimal', 'currency', 'date', 'choice', 'rating', 'flag', 'duration', 'barcode'] as const
export const all = [...simple, ...extended] as const
const kind = z.object({ const: z.string().optional(), enum: z.array(z.string()).optional() })
const variant = z.object({ properties: z.object({ kind }) })
const schema = z.object({
  properties: z.object({ fields: z.object({ items: z.object({ anyOf: z.array(variant) }) }) }),
})
export function offersScalars(input: unknown) {
  const source = schema.safeParse(input)
  if (!source.success) return false
  const kinds = source.data.properties.fields.items.anyOf.flatMap(({ properties: { kind } }) =>
    kind.const === undefined ? (kind.enum ?? []) : [kind.const],
  )
  return all.every((field) => kinds.includes(field))
}
function options(text: string) {
  return text.split('\n').map((label, index) => ({ id: 'o_' + String(index + 1), label }))
}
export function withKind({ id, label, required }: Field, kind: Field['kind']): Field {
  const base = { id, label, required }
  switch (kind) {
    case 'currency':
      return { ...base, kind, currency: 'USD', precision: 2 }
    case 'decimal':
      return { ...base, kind, unit: '', precision: 2 }
    case 'choice':
      return { ...base, kind, multiple: false, options: options('Open\nClosed') }
    case 'rating':
      return { ...base, kind, maximum: 5 }
    case 'barcode':
      return { ...base, kind, symbology: 'ean13' }
    case 'duration':
    case 'date':
    case 'email':
    case 'flag':
    case 'phone':
    case 'text':
    case 'url':
      return { ...base, kind }
  }
}
export function ScalarSettings({
  field,
  replace,
}: {
  readonly field: Field
  readonly replace: (field: Field) => void
}): ReactNode {
  const name = field.label
  if (field.kind === 'barcode') return <small>EAN-13 · 13 digits including the check digit</small>
  if (field.kind === 'duration') return <small>Elapsed H:MM:SS · hours may exceed 24</small>
  if (field.kind === 'date') return <small>Calendar date · no time zone conversion</small>
  if (field.kind === 'currency' || field.kind === 'decimal') {
    return (
      <div className="ao-record-settings">
        {field.kind === 'currency' ? (
          <label>
            Currency
            <input
              className="ao-input"
              aria-label={name + ' currency'}
              value={field.currency}
              maxLength={3}
              onChange={(e) => replace({ ...field, currency: e.currentTarget.value.toUpperCase() })}
            />
          </label>
        ) : (
          <label>
            Unit
            <input
              className="ao-input"
              aria-label={name + ' unit'}
              value={field.unit}
              maxLength={32}
              onChange={(e) => replace({ ...field, unit: e.currentTarget.value })}
            />
          </label>
        )}
        <label>
          Decimal places
          <input
            className="ao-input"
            aria-label={name + ' precision'}
            type="number"
            min={0}
            max={30}
            value={Number.isNaN(field.precision) ? '' : field.precision}
            onChange={(e) => replace({ ...field, precision: e.currentTarget.valueAsNumber })}
          />
        </label>
      </div>
    )
  }
  if (field.kind === 'rating')
    return (
      <label>
        Maximum rating
        <input
          className="ao-input"
          aria-label={name + ' maximum'}
          type="number"
          min={1}
          max={100}
          value={Number.isNaN(field.maximum) ? '' : field.maximum}
          onChange={(e) => replace({ ...field, maximum: e.currentTarget.valueAsNumber })}
        />
      </label>
    )
  if (field.kind === 'choice')
    return (
      <div className="ao-record-settings">
        <label>
          Options, one per line
          <textarea
            className="ao-input"
            aria-label={name + ' options'}
            value={field.options.map((o) => o.label).join('\n')}
            onChange={(e) => replace({ ...field, options: options(e.currentTarget.value) })}
          />
        </label>
        <label>
          <input
            type="checkbox"
            aria-label={name + ' multiple'}
            checked={field.multiple}
            onChange={(e) => replace({ ...field, multiple: e.currentTarget.checked })}
          />{' '}
          Allow several
        </label>
      </div>
    )
  return null
}
