import { lastingText, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'

import { barcode, decimal, duration, field, fieldId } from './scalar.ts'
export { fieldId, fieldInput } from './scalar.ts'
export const fields = z.array(field).min(1).refine(items => new Set(items.map(f => f.id)).size === items.length).readonly()
export const displayValue = lastingText('DisplayText', 32767)
export const displayText = displayValue.nullable()
export const assignment = record({ field: fieldId, display: displayText })
const assignments = listOf(assignment)
type Field = z.output<typeof field>
export interface ContactValue {
  readonly field: Field['id']
  readonly kind: Field['kind']
  readonly display: string | null
  readonly value: string | number | boolean | null
}
export interface ContactSchema {
  readonly fields: readonly Field[]
  readonly row: (values: readonly z.input<typeof assignment>[]) => readonly ContactValue[] | Refusal
}

const mailbox = z.email()
const website = z.url({ protocol: /^https?$/, hostname: z.regexes.domain })
const calendarDay = z.string().date()
function normalize(spec: Field, display: string): ContactValue['value'] | undefined {
  switch (spec.kind) {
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
  const known = new Set(parsed.data.map(f => f.id))
  return {
    fields: parsed.data,
    row: values => {
      const result = assignments.safeParse(values)
      if (!result.success) return refuse('invalid', 'Use field IDs and text or null')
      const given = new Map(result.data.map(v => [v.field, v.display]))
      if (given.size !== values.length || result.data.some(v => !known.has(v.field))) return refuse('invalid', 'Supply each known field at most once')
      const row: ContactValue[] = []
      for (const f of parsed.data) {
        const display = given.get(f.id) ?? null
        if (f.required && (display === null || display === '')) return refuse('invalid', 'Supply a value for ' + f.id)
        const value = display === null ? null : normalize(f, display)
        if (value === undefined) return refuse('invalid', 'Supply a valid ' + f.kind + ' for ' + f.id)
        row.push({ field: f.id, kind: f.kind, display, value })
      }
      return row
    },
  }
}
