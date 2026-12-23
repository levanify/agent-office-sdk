import { lastingText, record, refuse, type PdfReply } from '@office/core'
import { z } from 'zod'

export type FormField = NonNullable<PdfReply['field']>
export type Widget = FormField['widgets'][number]

const fieldId = z.string().regex(/^f_[1-9][0-9]{0,4}g0R$/)
const value = z.union([z.string().max(200), z.boolean()])
const fields = z.strictObject({ fieldId, value })
export const FillInput = fields.readonly()
export const FillCommand = fields.extend({ edit: z.literal('fill') })
export const Fill = fields.extend({ revision: z.int().nonnegative() })
export type Fill = z.input<typeof Fill>
const answer = z.union([lastingText('PdfFormAnswer', 200), z.boolean()])
export const FillChange = record({
  fieldId: z.pipe(fieldId, lastingText('PdfField', 10)),
  before: answer,
  after: answer,
})
export type FillChange = z.output<typeof FillChange>
export function sizeFor(widget: Pick<Widget, 'left' | 'right' | 'top' | 'bottom'>, value: string) {
  return Math.min(
    12,
    Math.floor(widget.top - widget.bottom - 4),
    Math.floor((widget.right - widget.left - 6) / (0.6 * Math.max(1, value.length))),
  )
}
export function answerProblem(field: FormField, input: string | boolean) {
  if (field.readOnly) return refuse('not_allowed', 'This PDF field is read-only')
  if (field.required && (input === '' || input === false)) return refuse('invalid', 'This PDF field requires an answer')
  if (field.kind === 'checkbox')
    return typeof input === 'boolean' ? undefined : refuse('invalid', 'Set the checkbox to true or false')
  if (typeof input !== 'string' || input.length > field.maxLength)
    return refuse('invalid', 'Supply a single answer within the field length limit')
  if (field.kind !== 'text' && !field.options.includes(input)) return refuse('invalid', 'Choose an available option')
  if (!/^[\x20-\x7E\xA0-\xFF]*$/.test(input))
    return refuse('unsupported', 'Use single-line text supported by the PDF appearance font')
  if (field.kind !== 'radio' && field.widgets.some((widget) => sizeFor(widget, input) < 6))
    return refuse('invalid', 'The answer does not fit all widgets')
  return undefined
}
