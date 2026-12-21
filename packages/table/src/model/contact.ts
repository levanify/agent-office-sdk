import { referenceIds } from './reference.ts'
import { isRefusal, lastingText, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'

import { barcode, decimal, duration, field, fieldId } from './scalar.ts'
export { fieldId, fieldInput } from './scalar.ts'
export const fields = z.array(field).min(1).refine(items => new Set(items.map(f => f.id)).size === items.length).readonly()
export const displayValue = lastingText('DisplayText', 32767).refine(text => text.isWellFormed())
export const displayText = displayValue.nullable()
export const assignment = record({ field: fieldId, display: displayText })
const assignments = listOf(assignment)
type Field = z.output<typeof field>
export interface ContactValue {
  readonly field: Field['id']
  readonly kind: Field['kind']
  readonly display: string | null
  readonly optionIds?: readonly string[]
  readonly value: string | number | boolean | null
}
export interface ContactSchema {
  readonly fields: readonly Field[]
  readonly accepts: (field: string, display: string) => boolean
  readonly row: (values: readonly z.input<typeof assignment>[]) => readonly ContactValue[] | Refusal
}

const mailbox = z.email()
const website = z.url({ protocol: /^https?$/, hostname: z.regexes.domain })
export const calendarDay = z.string().date()
function normalize(spec: Exclude<Field, { readonly kind: 'choice' }>, display: string): ContactValue['value'] | undefined {
  switch (spec.kind) {
    case 'file':
    case 'person': return referenceIds(spec.kind, display)?.join(',')
    case 'date': return calendarDay.safeParse(display).success ? display : undefined
    case 'flag': return display === 'true' ? true : display === 'false' ? false : undefined
    case 'rating': return /^[1-9]\d*$/.test(display) && Number(display) <= spec.maximum ? Number(display) : undefined
    case 'barcode': return barcode(display)
    case 'duration': return duration(display)
    case 'decimal':
    case 'currency': return decimal(display, spec.precision)
    case 'text': return display
    case 'phone': {
      if (!/^\+?(?:[0-9 -]|\(\d+\))+$/.test(display)) return undefined
      const digits = display.replace(/[ ()-]/g, '')
      return /^\+?\d{7,15}$/.test(digits) ? digits : undefined
    }
    case 'email': {
      if (!mailbox.safeParse(display).success) return undefined
      const at = display.indexOf('@')
      return display.slice(0, at) + display.slice(at).toLowerCase()
    }
    case 'url':
      return /^https?:\/\/[^/?#@]+(?:[/?#].*)?$/i.test(display) && !/[\s\\]/.test(display) && website.safeParse(display).success ? display : undefined
  }
}

export function contactSchema(input: readonly unknown[]): ContactSchema | Refusal {
  const parsed = fields.safeParse(input)
  if (!parsed.success) return refuse('invalid', 'Supply unique field IDs, nonblank labels, kinds and required flags')
  const choices = new Map<string, ReadonlyMap<string, string>>()
  for (const field of parsed.data) {
    if (field.kind === 'choice') choices.set(field.id, new Map(field.options.map(option => [option.id, option.label])))
  }
  function parseCell(f: Field, display: string | null): ContactValue | Refusal {
    if (f.required && (display === null || display === '')) return refuse('invalid', 'Supply a value for ' + f.id)
    if (f.kind === 'choice') {
      const optionIds = display === null ? [] : display.split(',')
      const options = choices.get(f.id)
      if ((!f.multiple && optionIds.length > 1) || new Set(optionIds).size !== optionIds.length) return refuse('invalid', 'Choose distinct options within the selection limit')
      const labels: string[] = []
      for (const id of optionIds) {
        const label = options?.get(id)
        if (label === undefined) return refuse('invalid', 'Choose existing option IDs')
        labels.push(label)
      }
      return { field: f.id, kind: f.kind, optionIds, value: display, display: display === null ? null : labels.join(', ') }
    }
    const value = display === null ? null : normalize(f, display)
    if (value === undefined) return refuse('invalid', 'Supply a valid ' + f.kind + ' for ' + f.id)
    return { field: f.id, kind: f.kind, display, value }
  }
  const known = new Map<string, Field>(parsed.data.map(f => [f.id, f]))
  return {
    fields: parsed.data,
    accepts: (field, display) => {
      const f = known.get(field)
      return f !== undefined && !isRefusal(parseCell(f, display))
    },
    row: values => {
      const result = assignments.safeParse(values)
      if (!result.success) return refuse('invalid', 'Use field IDs and text or null')
      const given = new Map(result.data.map(v => [v.field, v.display]))
      if (given.size !== values.length || result.data.some(v => !known.has(v.field))) return refuse('invalid', 'Supply each known field at most once')
      const row: ContactValue[] = []
      for (const f of parsed.data) {
        const display = given.get(f.id) ?? null
        const cell = parseCell(f, display)
        if (isRefusal(cell)) return cell
        row.push(cell)
      }
      return row
    },
  }
}

export function storedAssignment(cell: ContactValue) {
  const display = cell.optionIds === undefined ? cell.display : cell.optionIds.length === 0 ? null : cell.optionIds.join(',')
  return { field: cell.field, display }
}
