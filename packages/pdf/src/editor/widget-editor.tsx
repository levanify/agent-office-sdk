import { asked, beginWith, notDone } from '@office/draw/editor'
import type { FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Effect, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import type { PdfDocument } from '../model/pdf-document.ts'
import type { PageEntry } from '../model/page-arrangement.ts'
import { WidgetInput } from '../model/widget-design.ts'
import { readPages } from './arrange-pages.tsx'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly place: string
  readonly revision: number
  readonly hasFields: boolean
  readonly ready: boolean
}
const info = Schema.Struct({ fieldId: Schema.String, name: Schema.String })
const response = Schema.Struct({
  revision: Schema.Int,
  objects: Schema.Array(Schema.Struct({ pdf: Schema.Struct({ field: info }) })).check(Schema.isMinLength(1)),
  next: Schema.optional(Schema.String),
})
function choices(props: Props) {
  return Effect.gen(function* () {
    const pages = yield* readPages(props)
    const fields: (typeof info.Type)[] = []
    const { host, revision } = props
    if (props.hasFields) {
      let after: string | undefined
      do {
        const part = yield* asked(() =>
          host.ask(
            'fetch',
            {
              id: host.view().id,
              what: 'object',
              place: 'pdf.fields',
              limit: 4,
              ...(after === undefined ? {} : { after }),
            },
            response,
          ),
        )
        if (part.revision !== revision || host.view().revision !== revision)
          return yield* notDone('The PDF changed. Reopen Add field.')
        for (const { pdf } of part.objects) fields.push(pdf.field)
        after = part.next
        if (fields.length > 512) return yield* notDone('Too many fields in this form')
      } while (after !== undefined)
    }
    return { pages, fields }
  })
}
function placement(page: PageEntry) {
  const [x = 0, y = 0, right = 100, top = 40] = page.crop
  const left = Math.ceil(x) + 4
  const high = Math.floor(top) - 4
  return {
    pageId: page.id,
    left: String(left),
    bottom: String(Math.max(high - 24, Math.ceil(y) + 4)),
    right: String(Math.min(Math.floor(right) - 4, left + 160)),
    top: String(high),
  }
}
const sides = [
  ['left', 'Left'],
  ['bottom', 'Bottom'],
  ['right', 'Right'],
  ['top', 'Top'],
] as const
type Choice = Effect.Success<ReturnType<typeof choices>>
function DesignControls({
  host,
  ready,
  revision,
  close,
  pages,
  fields,
  start,
}: Props & Choice & { readonly close: () => void; readonly start: PageEntry }): ReactNode {
  const [kind, select] = useState('text')
  const [name, rename] = useState('')
  const [required, requireAnswer] = useState(false)
  const [before, insert] = useState('')
  const [options, setOptions] = useState('')
  const [items, place] = useState(() => [placement(start)])
  const [error, report] = useState<string>()
  const list = kind === 'choice' || kind === 'radio'
  function apply() {
    const widgets = items.map(({ pageId, left, bottom, right, top }) => ({
      pageId,
      left: Number(left),
      bottom: Number(bottom),
      right: Number(right),
      top: Number(top),
    }))
    const input = readAs(WidgetInput, {
      name,
      kind,
      required,
      widgets,
      ...(list ? { options: options.split('\n').map((s) => s.trim()) } : {}),
      ...(before !== '' ? { before } : {}),
    })
    if (Result.isFailure(input) || items.some((item) => Object.values(item).some((value) => value === ''))) {
      report('Use a name beginning with a letter or digit, whole coordinates and valid options.')
      return
    }
    const issue = host.edit([{ edit: 'formField', ...input.success }], 'Add form field', revision)
    if (issue === undefined) close()
    else report(issue.refusal.message)
  }
  return (
    <section className="pdf-arrange" aria-label="Create PDF field">
      <label>
        Field name <input value={name} maxLength={64} onChange={(event) => rename(event.currentTarget.value)} />
      </label>
      <label>
        Field kind{' '}
        <select value={kind} onChange={(event) => select(event.currentTarget.value)}>
          <option value="text">Text</option>
          <option value="checkbox">Checkbox</option>
          <option value="choice">Choice</option>
          <option value="radio">Radio group</option>
        </select>
      </label>
      <label>
        <input type="checkbox" checked={required} onChange={(event) => requireAnswer(event.currentTarget.checked)} />{' '}
        Required
      </label>
      {list ? (
        <label>
          {kind === 'radio' ? 'One export name per widget' : 'One option per line'}
          <textarea value={options} onChange={(event) => setOptions(event.currentTarget.value)} />
        </label>
      ) : null}
      <label>
        Insert before{' '}
        <select value={before} onChange={(event) => insert(event.currentTarget.value)}>
          <option value="">End of form</option>
          {fields.map((f) => (
            <option key={f.fieldId} value={f.fieldId}>
              {f.name}
            </option>
          ))}
        </select>
      </label>
      <p>Use PDF coordinates measured from the lower left, before rotation.</p>
      {items.map((item, i) => {
        const page = pages.find((p) => p.id === item.pageId)
        const label = 'Widget ' + String(i + 1)
        function update(next: typeof item) {
          place(items.map((old, j) => (i === j ? next : old)))
        }
        return (
          <fieldset key={label}>
            <legend>{label}</legend>
            <label>
              Page{' '}
              <select
                aria-label={label + ' page'}
                value={item.pageId}
                onChange={(event) => {
                  const id = event.currentTarget.value
                  const chosen = pages.find((p) => p.id === id)
                  if (chosen) update(placement(chosen))
                }}
              >
                {pages.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.page}
                  </option>
                ))}
              </select>
            </label>
            <small>Visible bounds {page?.crop.join(', ')}</small>
            {sides.map(([key, side]) => (
              <label key={key}>
                {side}{' '}
                <input
                  type="number"
                  aria-label={label + ' ' + side}
                  value={item[key]}
                  onChange={(event) => update({ ...item, [key]: event.currentTarget.value })}
                />
              </label>
            ))}
            {items.length > 1 ? (
              <button type="button" onClick={() => place(items.filter((_, j) => i !== j))}>
                Remove widget
              </button>
            ) : null}
          </fieldset>
        )
      })}
      {error !== undefined ? <p role="alert">{error}</p> : null}
      <button type="button" disabled={items.length >= 64} onClick={() => place([...items, placement(start)])}>
        Add widget
      </button>
      <button type="button" disabled={!ready || name === ''} onClick={apply}>
        Create field
      </button>
      <button type="button" onClick={close}>
        Cancel
      </button>
    </section>
  )
}
export function WidgetEditor(props: Props): ReactNode {
  const [data, show] = useState<Choice>()
  const [error, report] = useState<string>()
  const [waiting, wait] = useState(false)
  function open() {
    wait(true)
    report(undefined)
    beginWith(
      choices(props),
      (found) => {
        show(found)
        wait(false)
      },
      ({ message }) => {
        report(message)
        wait(false)
      },
    )
  }
  const start = data?.pages.find((p) => 'page ' + p.page === props.place) ?? data?.pages[0]
  return (
    <>
      <button
        type="button"
        disabled={!props.ready || waiting}
        aria-expanded={data !== undefined}
        onClick={() => (data === undefined ? open() : show(undefined))}
      >
        Add field
      </button>
      {error !== undefined ? <p role="alert">{error}</p> : null}
      {data && start ? <DesignControls {...props} {...data} start={start} close={() => show(undefined)} /> : null}
    </>
  )
}
