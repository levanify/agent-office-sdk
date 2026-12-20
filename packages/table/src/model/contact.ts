import { lastingId, lastingText, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'

export const fieldId = lastingId('Field', 'f_')
const label = lastingText('FieldLabel', 256, /\S/).refine(text => text.isWellFormed())
const kind = z.enum(['text', 'phone', 'email', 'url'])
export const fieldInput = record({ id: z.string(), label: z.string(), kind, required: z.boolean() })
export const field = record({ id: fieldId, label, kind, required: z.boolean() })
export const fields = z.array(field).min(1).refine(items => new Set(items.map(f => f.id)).size === items.length).readonly()
export const displayText = lastingText('DisplayText', 32767).refine(text => text.isWellFormed()).nullable()
export const assignment = record({ field: fieldId, display: displayText })
const assignments = listOf(assignment)
type Field = z.output<typeof field>
export interface ContactValue {
  readonly field: Field['id']
  readonly kind: Field['kind']
  readonly display: string | null
  readonly value: string | null
}
export interface ContactSchema {
  readonly fields: readonly Field[]
  readonly row: (values: readonly z.input<typeof assignment>[]) => readonly ContactValue[] | Refusal
}

const mailbox = z.email()
const website = z.url({ protocol: /^https?$/, hostname: z.regexes.domain })
function normalize(type: Field['kind'], display: string): string | undefined {
  switch (type) {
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
        const value = display === null ? null : normalize(f.kind, display)
        if (value === undefined) return refuse('invalid', 'Supply a valid ' + f.kind + ' for ' + f.id)
        row.push({ field: f.id, kind: f.kind, display, value })
      }
      return row
    },
  }
}
