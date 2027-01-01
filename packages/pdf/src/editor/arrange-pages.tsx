import { asked, beginWith, notDone } from '@office/draw/editor/effect'
import { BoxPreview } from './box-preview.tsx'
import type { FileHost, RawEdit } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import type { PdfDocument } from '../model/pdf-document.ts'
import type { PageEntry } from '../model/page-arrangement.ts'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly place: string
  readonly revision: number
  readonly ready: boolean
}
const index = Schema.Struct({
  revision: Schema.Int,
  next: Schema.optional(Schema.String),
  objects: Schema.Array(
    Schema.Struct({
      id: Schema.String,
      pdf: Schema.Struct({
        page: Schema.Int.check(Schema.isGreaterThan(0)),
        arrangement: Schema.Struct({
          bates: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(33))),
          pictures: Schema.optional(
            Schema.Array(Schema.String.check(Schema.isMaxLength(64))).check(Schema.isMaxLength(128)),
          ),
          watermarks: Schema.optional(
            Schema.Array(
              Schema.Struct({
                all: Schema.Boolean,
                layer: Schema.Literals(['background', 'foreground']),
                asset: Schema.Union([
                  Schema.Struct({ text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(64)) }),
                  Schema.Struct({ image: Schema.String.check(Schema.isMaxLength(64)) }),
                ]),
                opacity: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(1)),
              }),
            ).check(Schema.isMaxLength(2)),
          ),
          running: Schema.optional(
            Schema.Struct({
              header: Schema.String,
              footer: Schema.String,
              template: Schema.Struct({
                all: Schema.Boolean,
                header: Schema.String,
                footer: Schema.String,
                number: Schema.Struct({
                  start: Schema.Natural,
                  padding: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9)),
                }),
              }),
            }),
          ),
          angle: Schema.Int,
          media: Schema.optional(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(4, 4))),
          crop: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(4, 4)),
          unit: Schema.Finite,
          bookmarks: Schema.Array(Schema.Int),
          links: Schema.Array(Schema.String),
          destinations: Schema.Array(Schema.String),
          fields: Schema.Literals(['none', 'unsupported']),
        }),
      }),
    }),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
})
export function readPages({ host, revision }: Props) {
  return Effect.gen(function* () {
    const pages: (PageEntry & { readonly pictures?: readonly string[] | undefined })[] = []
    let after: string | undefined
    do {
      const part = yield* asked(() =>
        host.ask(
          'fetch',
          {
            id: host.view().id,
            what: 'object',
            place: 'pdf.pages',
            limit: 64,
            ...(after === undefined ? {} : { after }),
          },
          index,
        ),
      )
      if (part.revision !== revision || host.view().revision !== revision)
        return yield* notDone('This PDF changed. Open the page list again.')
      for (const { id, pdf } of part.objects) pages.push({ id, page: pdf.page, ...pdf.arrangement })
      after = part.next
      if (pages.length > 10000 || (after !== undefined && pages.length === 10000))
        return yield* notDone('Cannot read the whole page list.')
    } while (after !== undefined)
    return pages
  })
}
function references(page: PageEntry) {
  const groups = []
  if (page.bookmarks.length > 0) groups.push('Bookmarks ' + page.bookmarks.join(', '))
  if (page.links.length > 0) groups.push('Links ' + page.links.join(', '))
  if (page.destinations.length > 0) groups.push('Destinations ' + page.destinations.join(', '))
  return groups.length === 0 ? 'No incoming references' : groups.join(' · ')
}
export function offersArrangement(host: Props['host']) {
  return (
    host.canDo?.('pageBoxes') === true ||
    host.canDo?.('rotatePages') === true ||
    host.canDo?.('movePages') === true ||
    host.canDo?.('deletePages') === true
  )
}

export function ArrangePages(props: Props): ReactNode {
  const { host, revision, place, ready } = props
  const [pages, list] = useState<readonly PageEntry[]>()
  const [loading, load] = useState(false)
  const [error, report] = useState<string>()
  const [ids, select] = useState<readonly string[]>([])
  const [angle, turn] = useState(0)
  const [before, move] = useState('')
  const [confirm, warn] = useState(false)
  const [target, redirect] = useState('')
  const toggle = () => {
    report(undefined)
    if (pages !== undefined) {
      list(undefined)
      return
    }
    load(true)
    const open = (rows: readonly PageEntry[]): void => {
      load(false)
      const current = rows.find((row) => 'page ' + row.page === place) ?? rows[0]
      if (current === undefined) {
        report('Cannot locate this page.')
        return
      }
      select([current.id])
      turn(current.angle)
      move('')
      redirect('')
      warn(false)
      list(rows)
    }
    beginWith(readPages(props), open, ({ message }) => {
      report(message)
      load(false)
    })
  }
  const chosen = new Set(ids)
  const first = pages?.find((page) => chosen.has(page.id))
  const other = pages?.filter((page) => !chosen.has(page.id)) ?? []
  const unsupported = pages?.some((page) => page.fields !== 'none') ?? false
  const disabled = !ready || ids.length === 0 || unsupported
  const submit = (command: RawEdit, label: string) => {
    const result = host.edit([command], label, revision)
    report(result?.refusal.message)
    if (result === undefined) list(undefined)
  }
  const options = other.map(({ id, page }) => (
    <option key={id} value={id}>
      Page {page}
    </option>
  ))
  return (
    <>
      <button
        type="button"
        aria-expanded={pages !== undefined}
        disabled={!ready || loading}
        onClick={() => {
          toggle()
        }}
      >
        Arrange pages
      </button>
      {loading ? <span role="status">Reading page references…</span> : null}
      {error === undefined ? null : <span role="alert">{error}</span>}
      {pages === undefined ? null : (
        <section className="pdf-arrange" aria-label="Page arrangement">
          <strong>
            {ids.length} of {pages.length} selected
          </strong>
          {unsupported ? <p role="alert">Pages with form fields cannot be arranged.</p> : null}
          <div className="pdf-page-choices">
            {pages.map((page) => (
              <label key={page.id}>
                <input
                  type="checkbox"
                  checked={chosen.has(page.id)}
                  disabled={!ready || (!chosen.has(page.id) && ids.length >= 1000)}
                  onChange={(e) => {
                    select(e.currentTarget.checked ? [...ids, page.id] : ids.filter((id) => id !== page.id))
                    move('')
                    redirect('')
                    warn(false)
                    report(undefined)
                  }}
                />
                Page {page.page} · {page.angle}° · {page.id}
                {chosen.has(page.id) ? (
                  <>
                    <span>
                      Crop {page.crop.join(', ')} · Unit {page.unit}
                    </span>
                    <span>{references(page)}</span>
                  </>
                ) : null}
              </label>
            ))}
          </div>
          {first?.media !== undefined && host.canDo?.('pageBoxes') ? (
            <BoxPreview first={first} key={ids.join(',')} ids={ids} disabled={disabled} submit={submit} />
          ) : null}
          {host.canDo?.('rotatePages') ? (
            <div>
              <label>
                Clockwise orientation{' '}
                <select value={angle} onChange={(e) => turn(Number(e.currentTarget.value))}>
                  {[0, 90, 180, 270].map((value) => (
                    <option key={value} value={value}>
                      {value}°
                    </option>
                  ))}
                </select>
              </label>
              <button
                type="button"
                disabled={disabled}
                onClick={() => submit({ edit: 'rotatePages', ids, angle }, 'Rotate PDF pages')}
              >
                Apply rotation
              </button>
            </div>
          ) : null}
          {host.canDo?.('movePages') ? (
            <div>
              <label>
                Move before{' '}
                <select value={before} onChange={(e) => move(e.currentTarget.value)}>
                  <option value="">End of document</option>
                  {options}
                </select>
              </label>
              <button
                type="button"
                disabled={disabled}
                onClick={() =>
                  submit({ edit: 'movePages', ids, before: before === '' ? null : before }, 'Move PDF pages')
                }
              >
                Move pages
              </button>
              <span>In selection order</span>
            </div>
          ) : null}
          {host.canDo?.('deletePages') ? (
            <div>
              {confirm ? (
                <>
                  <label>
                    Incoming references{' '}
                    <select value={target} onChange={(e) => redirect(e.currentTarget.value)}>
                      <option value="">Keep referenced pages</option>
                      {options}
                    </select>
                  </label>
                  <span>
                    {target === ''
                      ? 'Removal stops if a surviving reference would break.'
                      : 'Redirect references to the chosen page.'}
                  </span>
                  <button
                    type="button"
                    disabled={disabled || other.length === 0}
                    onClick={() =>
                      submit(
                        {
                          edit: 'deletePages',
                          ids,
                          destinationPolicy: target === '' ? 'reject' : { redirect: target },
                        },
                        'Remove PDF pages',
                      )
                    }
                  >
                    Confirm removal
                  </button>
                  <button type="button" onClick={() => warn(false)}>
                    Cancel
                  </button>
                </>
              ) : (
                <button type="button" disabled={disabled || other.length === 0} onClick={() => warn(true)}>
                  Remove pages
                </button>
              )}
            </div>
          ) : null}
        </section>
      )}
    </>
  )
}
