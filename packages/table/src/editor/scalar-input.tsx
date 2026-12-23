import type { ReactNode } from 'react'
import type { Definition } from '../model/records.ts'
type Field = Definition['fields'][number]
export function details(field: Field) {
  switch (field.kind) {
    case 'currency':
      return field.currency + ' · ' + String(field.precision) + ' decimals'
    case 'decimal':
      return field.unit + ' · ' + String(field.precision) + ' decimals'
    case 'rating':
      return 'rating · 1 to ' + String(field.maximum)
    case 'date':
      return 'calendar date'
    case 'choice':
      return field.multiple ? 'multiple choices' : 'single choice'
    case 'barcode':
      return 'EAN-13 · 13 digits'
    case 'duration':
    case 'email':
    case 'file':
    case 'flag':
    case 'person':
    case 'phone':
    case 'text':
    case 'url':
      return field.kind
  }
}
export function ScalarInput({
  field,
  value,
  disabled,
  change,
}: {
  readonly field: Field
  readonly value: string | null
  readonly disabled: boolean
  readonly change: (value: string | null) => void
}): ReactNode {
  const props = { 'aria-label': field.label, className: 'ao-input', disabled }
  if (field.kind === 'barcode')
    return (
      <input
        {...props}
        type="text"
        inputMode="numeric"
        value={value ?? ''}
        onChange={(e) => change(e.currentTarget.value === '' ? null : e.currentTarget.value)}
      />
    )
  if (field.kind === 'duration')
    return (
      <input
        {...props}
        type="text"
        placeholder="H:MM:SS"
        value={value ?? ''}
        onChange={(e) => change(e.currentTarget.value === '' ? null : e.currentTarget.value)}
      />
    )
  if (field.kind === 'choice') {
    const selected = value?.split(',') ?? []
    return (
      <select
        {...props}
        multiple={field.multiple}
        value={field.multiple ? selected : (value ?? '')}
        onChange={(e) => {
          const chosen = Array.from(e.currentTarget.selectedOptions, (o) => o.value).filter((id) => id !== '')
          const keep = selected.filter((id) => chosen.includes(id))
          const ids = [...keep, ...chosen.filter((id) => !selected.includes(id))]
          change(ids.length === 0 ? null : ids.join(','))
        }}
      >
        {field.multiple ? null : <option value="">Unset</option>}
        {field.options.map((option) => (
          <option value={option.id} key={option.id}>
            {option.label}
          </option>
        ))}
      </select>
    )
  }
  if (field.kind === 'flag')
    return (
      <select
        {...props}
        value={value ?? ''}
        onChange={(e) => change(e.currentTarget.value === '' ? null : e.currentTarget.value)}
      >
        <option value="">Unset</option>
        <option value="true">Yes</option>
        <option value="false">No</option>
      </select>
    )
  if (field.kind === 'rating')
    return (
      <input
        {...props}
        type="number"
        min={1}
        max={field.maximum}
        value={value ?? ''}
        onChange={(e) => change(e.currentTarget.value === '' ? null : e.currentTarget.value)}
      />
    )
  if (field.kind === 'date')
    return (
      <input
        {...props}
        type="date"
        value={value ?? ''}
        onChange={(e) => change(e.currentTarget.value === '' ? null : e.currentTarget.value)}
      />
    )
  if (field.kind === 'decimal' || field.kind === 'currency')
    return (
      <input
        {...props}
        type="text"
        inputMode="decimal"
        maxLength={32767}
        value={value ?? ''}
        onChange={(e) => change(e.currentTarget.value === '' ? null : e.currentTarget.value)}
      />
    )
  return (
    <textarea
      {...props}
      rows={1}
      value={value ?? ''}
      maxLength={32767}
      onChange={(e) => change(e.currentTarget.value)}
    />
  )
}
