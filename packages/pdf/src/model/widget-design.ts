import { Amount, lastingText, record, refuse } from '@office/core'
import { z } from 'zod'
import type { FormField } from './form-field.ts'
const coordinate = z.int().min(-1000000).max(1000000)
const widget = z.strictObject({
  pageId: z.string().regex(/^[1-9][0-9]{0,4} 0 R$/),
  left: coordinate,
  bottom: coordinate,
  right: coordinate,
  top: coordinate,
})
const kind = z.enum(['text', 'checkbox', 'radio', 'choice'])
const fields = z.strictObject({
  kind,
  name: z.string().regex(/^[A-Za-z0-9][A-Za-z0-9 _-]{0,63}$/),
  widgets: z.array(widget).min(1).max(64).readonly(),
  options: z
    .array(
      z
        .string()
        .min(1)
        .max(64)
        .regex(/^[\x20-\x7e]+$/),
    )
    .max(64)
    .readonly()
    .optional(),
  before: z
    .string()
    .regex(/^f_[1-9][0-9]{0,4}g0R$/)
    .optional(),
  required: z.boolean().optional(),
})
export const WidgetInput = fields.readonly()
export const WidgetCommand = fields.extend({ edit: z.literal('formField') })
export const DesignField = fields.extend({ revision: z.int().nonnegative() })
type Request = z.input<typeof DesignField>
export type DesignField = { readonly [Field in keyof Request]: Exclude<Request[Field], undefined> }
const bound = z.pipe(coordinate, Amount)
export const Design = record({
  kind,
  name: lastingText('PdfFieldName', 64),
  widgets: z
    .array(record({ pageId: lastingText('PdfFormPage', 10), left: bound, right: bound, top: bound, bottom: bound }))
    .min(1)
    .max(64)
    .readonly(),
  before: lastingText('PdfField', 10).nullable(),
  required: z.boolean(),
  options: z.array(lastingText('PdfFieldOption', 64)).max(64).readonly(),
})
export type Design = z.output<typeof Design>
export function validateDesign(existing: readonly FormField[], input: Design) {
  if (existing.length >= 512) return refuse('unsupported', 'A PDF supports up to 512 form fields')
  if (existing.some((f) => f.name === input.name)) return refuse('invalid', 'Choose a unique field name')
  if (input.before !== null && !existing.some((f) => f.fieldId === input.before))
    return refuse('deleted', 'Choose a current field for focus order')
  const { kind, options, widgets } = input
  if (options.some((o) => o.trim() === '') || new Set(options).size !== options.length)
    return refuse('invalid', 'Choose distinct nonempty options')
  if (kind === 'radio') {
    if (
      widgets.length < 2 ||
      options.length !== widgets.length ||
      options.some((name) => name === 'Off' || !/^[A-Za-z][A-Za-z0-9_-]*$/.test(name))
    )
      return refuse('invalid', 'Give each radio button a distinct export name')
  } else if (kind === 'choice') {
    if (options.length === 0) return refuse('invalid', 'A choice needs at least one option')
  } else if (options.length !== 0) return refuse('invalid', 'Only radio and choice fields have options')
  const boxes: readonly z.input<typeof widget>[] = existing.flatMap((f) => f.widgets)
  for (const [i, w] of widgets.entries()) {
    if (w.right - w.left < 12 || w.top - w.bottom < 12)
      return refuse('invalid', 'Each field must be at least 12 units wide and high')
    if (kind === 'choice' && options.some((option) => option.length * 3.6 > w.right - w.left - 6))
      return refuse('invalid', 'Make room for the longest choice')
    if (
      [...boxes, ...widgets.slice(0, i)].some(
        (other) =>
          w.pageId === other.pageId &&
          w.left < other.right &&
          w.right > other.left &&
          w.bottom < other.top &&
          w.top > other.bottom,
      )
    )
      return refuse('invalid', 'Choose a location without another form control')
  }
  return undefined
}
