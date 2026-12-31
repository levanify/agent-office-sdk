import { taking, Amount, lastingText, record, refuse } from '@office/core'
import { Schema } from 'effect'
import type { FormField } from './form-field.ts'
const coordinate = Schema.Int.check(Schema.isGreaterThanOrEqualTo(-1000000), Schema.isLessThanOrEqualTo(1000000))
const widget = taking({
  pageId: Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/)),
  left: coordinate,
  bottom: coordinate,
  right: coordinate,
  top: coordinate,
})
const kind = Schema.Literals(['text', 'checkbox', 'radio', 'choice'])
const fields = taking({
  kind,
  name: Schema.String.check(Schema.isPattern(/^[A-Za-z0-9][A-Za-z0-9 _-]{0,63}$/)),
  widgets: Schema.Array(widget).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
  options: Schema.optional(
    Schema.Array(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(64), Schema.isPattern(/^[\x20-\x7e]+$/)),
    ).check(Schema.isMaxLength(64)),
  ),
  before: Schema.optional(Schema.String.check(Schema.isPattern(/^f_[1-9][0-9]{0,4}g0R$/))),
  required: Schema.optional(Schema.Boolean),
})
export const WidgetInput = fields
export const WidgetCommand = taking({ ...fields.fields, edit: Schema.Literal('formField') })
export const DesignField = taking({ ...fields.fields, revision: Schema.Natural })
type Request = typeof DesignField.Encoded
export type DesignField = { readonly [Field in keyof Request]: Exclude<Request[Field], undefined> }
const bound = coordinate.pipe(Schema.decodeTo(Amount))
export const Design = record({
  kind,
  name: lastingText('PdfFieldName', 64),
  widgets: Schema.Array(
    record({ pageId: lastingText('PdfFormPage', 10), left: bound, right: bound, top: bound, bottom: bound }),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
  before: Schema.NullOr(lastingText('PdfField', 10)),
  required: Schema.Boolean,
  options: Schema.Array(lastingText('PdfFieldOption', 64)).check(Schema.isMaxLength(64)),
})
export type Design = typeof Design.Type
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
  const boxes: readonly (typeof widget.Encoded)[] = existing.flatMap((f) => f.widgets)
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
