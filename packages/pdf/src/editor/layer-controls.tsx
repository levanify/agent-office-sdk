import { useState, type ReactNode } from 'react'
import { Schema } from 'effect'
import { isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import type { PdfDocument } from '../model/pdf-document.ts'
import { LayerId, type Layer } from '../model/layers.ts'
import { pdfPageAt, pdfRender } from '../model/page-request.ts'

type Host = FileHost<PdfDocument>
const result = Schema.Struct({
  revision: Schema.Int,
  next: Schema.optional(Schema.String),
  objects: Schema.Array(
    Schema.Struct({
      id: LayerId,
      pdfLayer: Schema.Struct({
        name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
        view: Schema.Boolean,
        print: Schema.Boolean,
        order: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(512)),
        locked: Schema.Boolean,
      }),
    }),
  ).check(Schema.isMaxLength(64)),
})
async function settings(host: Host, revision: number, loading: () => boolean) {
  const layers: Layer[] = []
  let after: string | undefined
  do {
    const page = await host.ask(
      'fetch',
      { id: host.view().id, what: 'object', place: 'pdf.layers', ...(after === undefined ? {} : { after }) },
      result,
    )
    if (!loading()) return []
    if (page.revision !== revision) throw Error('This PDF changed. Reopen the layers.')
    for (const { id, pdfLayer } of page.objects) layers.push({ id, ...pdfLayer })
    after = page.next
    if (layers.length > 512 || (after !== undefined && (page.objects.length === 0 || layers.length === 512)))
      throw Error('Cannot read all layers.')
  } while (after !== undefined)
  return layers
}
function Panel({ host, revision }: { readonly host: Host; readonly revision: number }): ReactNode {
  const [layers, show] = useState<readonly Layer[]>()
  const [error, setError] = useState<string>()
  const [pending, reflect] = useState<{ readonly id: Layer['id']; readonly view?: boolean; readonly print?: boolean }>()
  const [load] = useState(() => () => {
    let current = true
    const report = (reason: unknown): void => {
      if (current) setError(reason instanceof Error ? reason.message : 'Cannot read the PDF layers.')
    }
    void settings(host, revision, () => current).then((items) => {
      if (current) show(items)
    }, report)
    return () => {
      current = false
    }
  })
  const waiting = useRead(host, (v) => v.waiting > 0)
  const editable =
    useRead(
      host,
      (v) => v.connected && v.waiting === 0 && v.revision === revision && (v.role === 'editor' || v.role === 'owner'),
    ) && host.canDo?.('setLayer')
  return (
    <section className="pdf-layers" aria-label="PDF layers" ref={load}>
      {error === undefined ? null : <p role="alert">{error}</p>}
      {layers === undefined ? (
        error === undefined ? (
          <span role="status">Loading layers…</span>
        ) : null
      ) : layers.length === 0 ? (
        <span>No layers</span>
      ) : (
        <ol>
          {layers.map(({ id, name, order, view, print, locked }) => {
            const change = (
              choice: { readonly view: boolean } | { readonly print: boolean } | { readonly order: number },
            ) => {
              const problem = host.edit([{ edit: 'setLayer', id, revision, ...choice }], 'Change PDF layer', revision)
              reflect(problem === undefined && !('order' in choice) ? { id, ...choice } : undefined)
              setError(problem?.refusal.message)
            }
            const intent = waiting && pending?.id === id ? pending : undefined
            const disabled = locked || !editable
            return (
              <li key={id}>
                <strong>
                  {order}. {name}
                </strong>
                <label>
                  <input
                    type="checkbox"
                    aria-label={'Show ' + name}
                    checked={intent?.view ?? view}
                    disabled={disabled}
                    onChange={(event) => change({ view: event.currentTarget.checked })}
                  />
                  Screen
                </label>
                <label>
                  <input
                    type="checkbox"
                    aria-label={'Print ' + name}
                    checked={intent?.print ?? print}
                    disabled={disabled}
                    onChange={(event) => change({ print: event.currentTarget.checked })}
                  />
                  Print
                </label>
                {locked ? (
                  <span>Locked</span>
                ) : !editable ? null : (
                  <>
                    <button
                      type="button"
                      aria-label={'Move ' + name + ' up'}
                      disabled={order === 1}
                      onClick={() => change({ order: order - 1 })}
                    >
                      ↑
                    </button>
                    <button
                      type="button"
                      aria-label={'Move ' + name + ' down'}
                      disabled={order === layers.length}
                      onClick={() => change({ order: order + 1 })}
                    >
                      ↓
                    </button>
                  </>
                )}
              </li>
            )
          })}
        </ol>
      )}
    </section>
  )
}
export function LayerControls({
  host,
  revision,
  place,
  preview,
}: {
  readonly host: Host
  readonly revision: number
  readonly place: string
  readonly preview: (place: string) => void
}): ReactNode {
  const [open, toggle] = useState(false)
  const page = pdfPageAt(place)
  const current = isRefusal(page) || 'size' in page ? undefined : page
  const printed = current?.intent === 'print'
  return (
    <>
      <button type="button" aria-expanded={open} onClick={() => toggle(!open)}>
        Layers
      </button>
      {current !== undefined && (open || printed) ? (
        <label>
          <input
            type="checkbox"
            checked={printed}
            onChange={(event) => {
              const request = pdfRender({ ...current, intent: event.currentTarget.checked ? 'print' : 'view' })
              if (!isRefusal(request)) preview(request.place)
            }}
          />
          Print preview
        </label>
      ) : null}
      {open ? <Panel key={revision} host={host} revision={revision} /> : null}
    </>
  )
}
