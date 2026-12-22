import type { FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import type { PdfDocument } from '../model/pdf-document.ts'
import { answerProblem, type FormField } from '../model/form-field.ts'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly editable: boolean
  readonly ready: boolean
}
const field = z.object({
  fieldId: z.string(),
  name: z.string(),
  kind: z.enum(['text', 'radio', 'choice', 'checkbox']),
  value: z.union([z.boolean(), z.string()]),
  readOnly: z.boolean(),
  required: z.boolean(),
  maxLength: z.int().positive(),
  options: z.array(z.string()),
  widgets: z
    .array(
      z.object({
        id: z.string(),
        pageId: z.string(),
        tab: z.int().positive(),
        framed: z.boolean().optional(),
        page: z.int().positive(),
        left: z.number(),
        right: z.number(),
        top: z.number(),
        bottom: z.number(),
        on: z.string().optional(),
      }),
    )
    .min(1),
})
const form = z.object({
  revision: z.int(),
  objects: z.array(z.object({ pdf: z.object({ field }) })).max(4),
  next: z.string().optional(),
})
function Controls({
  host,
  revision,
  editable,
  ready,
  after,
  move,
  back,
}: Props & {
  readonly after: string | undefined
  readonly move: (next: string) => void
  readonly back: () => void
}): ReactNode {
  const [page, show] = useState<z.output<typeof form>>()
  const [values, set] = useState<ReadonlyMap<string, string | boolean>>(new Map())
  const [error, setError] = useState<string>()
  const [start] = useState(() => () => {
    let active = true
    function report(reason: unknown) {
      if (active) setError(reason instanceof Error ? reason.message : 'Cannot read this form')
    }
    void host
      .ask(
        'fetch',
        {
          id: host.view().id,
          what: 'object',
          place: 'pdf.fields',
          limit: 4,
          ...(after === undefined ? {} : { after }),
        },
        form,
      )
      .then((result) => {
        if (!active) return
        if (result.revision !== revision) setError('The PDF changed. Reopen form fields.')
        else show(result)
      }, report)
    return () => {
      active = false
    }
  })
  function change(item: FormField, value: string | boolean) {
    const next = new Map(values)
    if (value === item.value) next.delete(item.fieldId)
    else next.set(item.fieldId, value)
    set(next)
    setError(undefined)
  }
  function apply() {
    if (!page || !editable || !ready) return
    const edits = []
    for (const {
      pdf: { field: item },
    } of page.objects) {
      const value = values.get(item.fieldId)
      if (value === undefined) continue
      const problem = answerProblem(item, value)
      if (problem) {
        setError(item.name + ' — ' + problem.message)
        return
      }
      edits.push({ edit: 'fill', fieldId: item.fieldId, value })
    }
    const reason = host.edit(edits, 'Fill PDF fields', revision)
    if (reason !== undefined) setError(reason.refusal.message)
  }
  const next = page?.next
  return (
    <section aria-label="PDF form fields" ref={start}>
      {page === undefined && error === undefined ? <p role="status">Loading form fields…</p> : null}
      {page?.objects.map(({ pdf: { field: item } }) => {
        const value = values.get(item.fieldId) ?? item.value
        const disabled = !editable || item.readOnly || !ready
        const label = item.name
        return (
          <div key={item.fieldId}>
            <label>
              {label}{' '}
              {item.kind === 'checkbox' ? (
                <input
                  type="checkbox"
                  checked={value === true}
                  disabled={disabled}
                  required={item.required}
                  onChange={(event) => change(item, event.currentTarget.checked)}
                />
              ) : item.kind === 'text' ? (
                <input
                  value={String(value)}
                  disabled={disabled}
                  required={item.required}
                  maxLength={item.maxLength}
                  onChange={(event) => change(item, event.currentTarget.value)}
                />
              ) : (
                <select
                  value={String(value)}
                  disabled={disabled}
                  required={item.required}
                  onChange={(event) => change(item, event.currentTarget.value)}
                >
                  {item.value === '' ? (
                    <option value="" disabled>
                      Choose an option
                    </option>
                  ) : null}
                  {item.options.map((option) => (
                    <option key={option} value={option}>
                      {option}
                    </option>
                  ))}
                </select>
              )}
            </label>
            <small>
              {item.readOnly ? 'Read only · ' : item.required ? 'Required · ' : ''}
              {item.widgets.length === 1 ? 'Page ' : 'Pages '}
              {item.widgets.map((w) => w.page).join(', ')}
            </small>
          </div>
        )
      })}
      {error !== undefined ? <p role="alert">{error}</p> : null}
      {editable ? (
        <button type="button" disabled={!ready || values.size === 0} onClick={apply}>
          Apply answers
        </button>
      ) : null}
      {after !== undefined ? (
        <button type="button" disabled={values.size !== 0} onClick={back}>
          Previous fields
        </button>
      ) : null}
      {next !== undefined ? (
        <button type="button" disabled={values.size !== 0} onClick={() => move(next)}>
          Next fields
        </button>
      ) : null}
    </section>
  )
}
export function FormEditor(props: Props): ReactNode {
  const [expanded, expand] = useState(false)
  const [history, visit] = useState<readonly string[]>([])
  const after = history.at(-1)
  return (
    <>
      <button type="button" aria-expanded={expanded} onClick={() => expand(!expanded)}>
        Form fields
      </button>
      {expanded ? (
        <Controls
          key={props.revision + '/' + (after ?? '')}
          {...props}
          after={after}
          back={() => visit(history.slice(0, -1))}
          move={(next) => visit([...history, next])}
        />
      ) : null}
    </>
  )
}
