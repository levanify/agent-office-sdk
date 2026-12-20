import { isRefusal, listOf, record, refuse, RequestId, type Refusal, type SessionEvent } from '@office/core'
import type { z } from 'zod'
import { assignment } from '../model/contact.ts'
import { formId, preview } from '../model/form.ts'
import type { BaseReader } from '../model/records.ts'
import { denied, recipient, scope, type ResolveAccess } from './publication.ts'

const policy = record({ ...scope, form: formId })
const answers = listOf(assignment)
type Answers = z.input<typeof answers>
interface Session {
  readonly reader: BaseReader | undefined
  readonly revision: number
  readonly editAt: (revision: number, edits: readonly { readonly edit: 'submitForm'; readonly form: string; readonly version: number; readonly answers: Answers }[]) => SessionEvent | Refusal
}
const stale = () => refuse('changed_since', 'Refresh the form and use a new request for changed answers')
const invalid = () => refuse('invalid', 'Supply a valid request and visible answers')

export function publications(session: Session) {
  const receipts = new Map<string, string | null>()
  return function publish(input: z.input<typeof policy>, resolve: ResolveAccess) {
    const parsed = policy.safeParse(input)
    if (!parsed.success) return denied()
    const grant = parsed.data
    function current() {
      const subject = recipient(grant, resolve)
      if (isRefusal(subject)) return subject
      const spec = session.reader?.forms.get(grant.form)
      if (spec === undefined) return denied()
      const table = session.reader?.tables.get(spec.table)
      if (table === undefined) return denied()
      const fields = new Map(table.definition.fields.map(f => [f.id, f]))
      for (const q of spec.questions) {
        const field = fields.get(q.field)
        if (field === undefined || field.kind === 'file' || field.kind === 'person') return denied()
      }
      return { subject, spec, fields }
    }
    const initial = current()
    if (isRefusal(initial)) return initial
    return Object.freeze({
      preview: (input: Answers) => {
        const view = current()
        if (isRefusal(view)) return view
        const { spec, fields } = view
        const visible = preview(session.reader, spec.id, input)
        if (isRefusal(visible)) return visible
        const questions = visible.map(question => {
          const field = fields.get(question.field)
          if (field === undefined) throw new Error('Missing checked form field')
          return { ...question, label: field.label, kind: field.kind }
        })
        return { version: spec.version, label: spec.label, questions }
      },
      submit: (request: string, version: number, input: Answers) => {
        const view = current()
        if (isRefusal(view)) return view
        const { spec, subject } = view
        if (version !== spec.version) return stale()
        const id = RequestId.safeParse(request), values = answers.safeParse(input)
        if (!id.success || !values.success) return invalid()
        const key = JSON.stringify([grant.tenant, grant.publication, grant.form, subject, id.data])
        const payload = JSON.stringify([version, values.data.toSorted((a, b) => a.field < b.field ? -1 : a.field > b.field ? 1 : 0)])
        const prior = receipts.get(key)
        const receipt = { accepted: id.data }
        if (prior !== undefined) return prior === payload ? receipt : stale()
        receipts.set(key, null)
        try {
          const result = session.editAt(session.revision, [{ edit: 'submitForm', form: spec.id, version, answers: values.data }])
          if (isRefusal(result)) return result.refused === 'invalid' ? invalid() : denied()
          receipts.set(key, payload)
          return receipt
        } finally {
          if (receipts.get(key) === null) receipts.delete(key)
        }
      },
    })
  }
}
