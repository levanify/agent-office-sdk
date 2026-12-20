import { defineEdit, isRefusal, record, refuse } from '@office/core'
import { z } from 'zod'
import { evaluate, formId } from '../../model/form.ts'
import { answerList, missing, newRow, submission } from '../../model/record-change.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const submitForm = defineEdit<BaseReader, Base>()({
  ...recordChange, name: 'submitForm', role: 'editor', says: 'Create a record from visible answers to one form version',
  stored: submission, input: record({ form: z.string(), version: z.int().positive(), answers: answerList }),
  example: { form: 'm_1', version: 1, answers: [{ field: 'f_1', display: 'team@example.org' }] },
  resolve: (state, input, context) => {
    const key = formId.safeParse(input.form)
    if (!key.success) return refuse('invalid', 'Supply a form ID')
    const spec = state.forms.get(key.data)
    if (spec === undefined) return missing()
    if (spec.version !== input.version) return refuse('changed_since', 'Read the current form version')
    const visible = evaluate(spec, input.answers, true)
    if (isRefusal(visible)) return visible
    const item = newRow(state, spec.table, input.answers, context)
    if (isRefusal(item)) return item
    return submission.parse({ ...item, kind: 'submission', form: spec.id, version: spec.version })
  },
})
