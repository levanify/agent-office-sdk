import { lastingId, lastingNumber, lastingText, record } from '@office/core'
import { z } from 'zod'

const places = lastingNumber('DecimalPlaces').refine((n) => Number.isInteger(n) && n >= 0 && n <= 30)
const stars = lastingNumber('RatingMaximum').refine((n) => Number.isInteger(n) && n > 0 && n <= 100)
const unit = lastingText('QuantityUnit', 32)
const currency = lastingText('CurrencyCode', 3, /^[A-Z]{3}$/)

export const fieldId = lastingId('Field', 'f_')
export const optionId = lastingId('ChoiceOption', 'o_')
export const optionLabel = lastingText('OptionLabel', 256, /\S/).refine((text) => text.isWellFormed())
const options = z
  .array(record({ id: optionId, label: optionLabel }))
  .min(1)
  .refine((items) => new Set(items.map((o) => o.id)).size === items.length)
  .readonly()
const label = lastingText('FieldLabel', 256, /\S/).refine((text) => text.isWellFormed())
const kind = z.enum(['text', 'phone', 'email', 'url', 'date', 'duration', 'flag', 'person', 'file'])
const input = Object.freeze({ id: z.string(), label: z.string(), required: z.boolean() })
const stored = Object.freeze({ id: fieldId, label, required: z.boolean() })
const configured = [
  record({
    ...input,
    kind: z.literal('choice'),
    multiple: z.boolean(),
    options: z.array(record({ id: z.string(), label: z.string() })).readonly(),
  }),
  record({ ...input, kind: z.literal('decimal'), precision: z.number(), unit: z.string() }),
  record({ ...input, kind: z.literal('currency'), precision: z.number(), currency: z.string() }),
  record({ ...input, kind: z.literal('rating'), maximum: z.number() }),
] as const
export const scalarFieldInput = z.union([
  record({ ...input, kind: z.enum(['text', 'phone', 'email', 'url', 'date', 'flag', 'duration']) }),
  ...configured,
])
export const fieldInput = z.union([
  record({ ...input, kind }),
  ...configured,
  record({ ...input, kind: z.literal('barcode'), symbology: z.literal('ean13') }),
])
export const field = z.union([
  record({ ...stored, kind }),
  record({ ...stored, kind: z.literal('choice'), multiple: z.boolean(), options }),
  record({ ...stored, kind: z.literal('decimal'), precision: places, unit }),
  record({ ...stored, kind: z.literal('currency'), precision: places, currency }),
  record({ ...stored, kind: z.literal('rating'), maximum: stars }),
  record({ ...stored, kind: z.literal('barcode'), symbology: z.literal('ean13') }),
])

export function decimal(text: string, precision: number): string | undefined {
  if (!/^[+-]?\d+(?:\.\d+)?$/.test(text)) return undefined
  const [whole = '', fraction = ''] = text.replace(/^[+-]/, '').split('.')
  if (fraction.length > precision) return undefined
  const integer = whole.replace(/^0+(?=\d)/, '')
  let end = fraction.length
  while (end > 0 && fraction[end - 1] === '0') end--
  const tail = fraction.slice(0, end)
  const sign = text.startsWith('-') && (integer !== '0' || tail !== '') ? '-' : ''
  return sign + integer + (tail === '' ? '' : '.' + tail)
}

export function compareDecimal(left: string, right: string): number {
  const negative = left.startsWith('-')
  if (negative !== right.startsWith('-')) return negative ? -1 : 1
  const placesLeft = left.indexOf('.') < 0 ? left.length : left.indexOf('.')
  const placesRight = right.indexOf('.') < 0 ? right.length : right.indexOf('.')
  const order = placesLeft !== placesRight ? placesLeft - placesRight : left < right ? -1 : left > right ? 1 : 0
  return negative ? -order : order
}

export function barcode(text: string): string | undefined {
  if (!/^\d{13}$/.test(text)) return undefined
  const sum = Array.from(text).reduce((total, digit, i) => total + Number(digit) * (i % 2 === 0 ? 1 : 3), 0)
  return sum % 10 === 0 ? text : undefined
}

export function duration(text: string): number | undefined {
  if (!/^\d+:[0-5]\d:[0-5]\d$/.test(text)) return undefined
  const [hours = 0, minutes = 0, seconds = 0] = text.split(':').map(Number)
  const total = hours * 3600 + minutes * 60 + seconds
  return Number.isSafeInteger(total) ? total : undefined
}
