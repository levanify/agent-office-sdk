import { isRefusal, lastingId, lastingNumber, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { assignment, displayValue, fieldId } from './contact.ts'
import { tableId, tableLabel, type BaseReader, type TableReader } from './records.ts'

export const formId = lastingId('Form', 'm_')
export const questionInput = record({
  field: z.string(), required: z.boolean(), when: record({ field: z.string(), equals: z.string() }).optional(),
})
const question = record({
  field: fieldId, required: z.boolean(), when: record({ field: fieldId, equals: displayValue }).optional(),
})
export const formVersion = lastingNumber('FormVersion').refine(n => Number.isSafeInteger(n) && n > 0)
export const form = record({ id: formId, version: formVersion, table: tableId, label: tableLabel, questions: listOf(question) })
export type Form = z.output<typeof form>
export interface Visible { readonly field: z.output<typeof fieldId>; readonly required: boolean }
const answers = listOf(assignment)
const invalid = () => refuse('invalid', 'Use unique visible fields, include required answers and apply conditions only to previous questions')

export function validForm(table: TableReader, spec: Form): boolean {
  if (spec.questions.length === 0) return false
  const seen = new Set<string>()
  const fields = new Map(table.definition.fields.map(f => [f.id, f]))
  for (const q of spec.questions) {
    const field = fields.get(q.field)
    if (seen.has(q.field) || field === undefined || (q.when !== undefined && !seen.has(q.when.field))) return false
    if (q.when !== undefined && !table.schema.accepts(q.when.field, q.when.equals)) return false
    if (field.required && (!q.required || q.when !== undefined)) return false
    seen.add(q.field)
  }
  return table.definition.fields.every(field => !field.required || seen.has(field.id))
}

export function evaluate(spec: Form, input: readonly z.input<typeof assignment>[], submit: boolean): readonly Visible[] | Refusal<'invalid'> {
  const result = answers.safeParse(input)
  if (!result.success) return invalid()
  const given = new Map(result.data.map(v => [v.field, v.display]))
  if (given.size !== input.length) return invalid()
  const visible: Visible[] = []
  const allowed = new Set<string>()
  for (const q of spec.questions) {
    if (q.when !== undefined && (!allowed.has(q.when.field) || given.get(q.when.field) !== q.when.equals)) continue
    const answer = given.get(q.field)
    if (submit && q.required && (answer === undefined || answer === null || answer === '')) return invalid()
    allowed.add(q.field)
    visible.push({ field: q.field, required: q.required })
  }
  if (result.data.some(v => !allowed.has(v.field))) return invalid()
  return visible
}

export function preview(state: BaseReader | undefined, id: string, input: readonly z.input<typeof assignment>[]) {
  const key = formId.safeParse(id)
  if (!key.success) return refuse('invalid', 'Supply a form ID')
  const spec = state?.forms.get(key.data)
  const table = spec === undefined ? undefined : state?.tables.get(spec.table)
  if (spec === undefined || table === undefined) return refuse('deleted', 'Choose an existing form')
  const visible = evaluate(spec, input, false)
  if (isRefusal(visible)) return visible
  return input.some(item => item.display !== null && !table.schema.accepts(item.field, item.display)) ? invalid() : visible
}
