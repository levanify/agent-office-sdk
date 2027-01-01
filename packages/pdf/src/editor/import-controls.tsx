import { byDefault, readAs, isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { asked, beginWith, notDone } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Effect, Result, Schema } from 'effect'
import { EditText, RunId, Literal } from '../model/imported-run.ts'
import type { PdfDocument } from '../model/pdf-document.ts'
import { hit, pdfReplace, ReplacePlan, type ReplaceQuery } from '../model/replacement.ts'
import type { Highlight } from './find-text.tsx'

type Host = FileHost<PdfDocument>
interface Props {
  readonly host: Host
  readonly page: number
  readonly revision: number
  readonly select: (match: Highlight | undefined) => void
}
const source = Schema.Struct({
  id: RunId,
  pdf: Schema.Struct({
    page: Schema.Int.check(Schema.isGreaterThan(0)),
    run: Schema.Struct({ text: Literal, size: Schema.Finite.check(Schema.isGreaterThan(0)), font: Schema.String }),
  }),
})
const runs = Schema.Struct({
  revision: Schema.Int,
  objects: byDefault(Schema.Array(source).check(Schema.isMaxLength(1)), []),
})
const details = Schema.Struct({
  width: Schema.Finite.check(Schema.isGreaterThan(0)),
  height: Schema.Finite.check(Schema.isGreaterThan(0)),
  hit,
})
const preview = Schema.Struct({
  revision: Schema.Int,
  objects: Schema.Array(Schema.Struct({ pdf: details })).check(Schema.isMinLength(1), Schema.isMaxLength(1024)),
  next: Schema.optional(Schema.String),
})
const readPlan = Schema.decodeUnknownEffect(ReplacePlan)
type Review = { readonly plan: typeof ReplacePlan.Type; readonly areas: readonly (typeof details.Type)[] }
function ReviewChanges({ host, revision, select }: Props): ReactNode {
  const [query, find] = useState('')
  const [replacement, replace] = useState('')
  const [sensitive, exact] = useState(false)
  const [reviewed, show] = useState<Review>()
  const [reached, begin] = useState<{ readonly revision: number; readonly from: ReplaceQuery['from'] }>()
  const [error, report] = useState<string>()
  const [busy, load] = useState(false)
  const ready = useRead(host, (v) => v.revision === revision && v.waiting === 0 && v.connected)
  const review = reviewed?.plan.revision === revision ? reviewed : undefined
  const cursor = reached?.revision === revision ? reached.from : undefined
  const clear = () => {
    report(undefined)
    show(undefined)
    select(undefined)
  }
  const highlight = ({ width, height, hit: item }: typeof details.Type) =>
    select({
      revision,
      page: item.page,
      width,
      height,
      match: { text: item.text, quads: item.quads.map((q) => [...q]) },
    })
  const inspect = (policy: 'all' | 'next') => {
    clear()
    const options = {
      query,
      replacement,
      policy,
      caseSensitive: sensitive,
      ...(policy === 'next' && cursor !== undefined ? { from: cursor } : {}),
    }
    const ask = pdfReplace(options)
    if (isRefusal(ask)) {
      report(ask.message)
      return
    }
    load(true)
    const areas: (typeof details.Type)[] = []
    const looked = Effect.gen(function* () {
      let after: string | undefined
      do {
        const reply = yield* asked(() =>
          host.ask('fetch', { id: host.view().id, ...ask, ...(after === undefined ? {} : { after }) }, preview),
        )
        if (host.view().revision !== revision || reply.revision !== revision)
          return yield* notDone('The PDF changed. Preview again.')
        areas.push(...reply.objects.map((item) => item.pdf))
        if (areas.length > 1024) return yield* notDone('Narrow the search.')
        after = reply.next
      } while (after !== undefined)
      return yield* readPlan({
        ...options,
        scope: 'imported',
        revision,
        hits: areas.map((item) => item.hit),
      }).pipe(Effect.catch((error) => notDone(error.message, error)))
    })
    beginWith(
      looked,
      (plan) => {
        show({ plan, areas })
        const first = areas[0]
        if (first !== undefined) highlight(first)
        load(false)
      },
      ({ message }) => {
        report(message)
        load(false)
      },
    )
  }
  const apply = () => {
    if (review === undefined) return
    const failure = host.edit([{ edit: 'replaceText', ...review.plan }], 'Replace imported PDF text', revision)
    report(failure?.refusal.message)
  }
  return (
    <>
      <div>
        <label>
          Find imported text{' '}
          <input
            type="text"
            maxLength={256}
            disabled={busy}
            value={query}
            onChange={(e) => {
              clear()
              find(e.currentTarget.value)
              begin(undefined)
            }}
          />
        </label>
        <label>
          Replace with{' '}
          <input
            type="text"
            maxLength={256}
            disabled={busy}
            value={replacement}
            onChange={(e) => {
              clear()
              replace(e.currentTarget.value)
            }}
          />
        </label>
        <label>
          <input
            type="checkbox"
            disabled={busy}
            checked={sensitive}
            onChange={(e) => {
              clear()
              exact(e.currentTarget.checked)
              begin(undefined)
            }}
          />{' '}
          Match case
        </label>
        <button type="button" disabled={busy || !ready} onClick={() => inspect('next')}>
          Preview next
        </button>
        <button type="button" disabled={busy || !ready} onClick={() => inspect('all')}>
          Preview all
        </button>
        {cursor === undefined ? null : (
          <button
            type="button"
            disabled={busy}
            onClick={() => {
              clear()
              begin(undefined)
            }}
          >
            From beginning
          </button>
        )}
      </div>
      {error === undefined ? null : <p role="alert">{error}</p>}
      {busy ? <p role="status">Finding imported text…</p> : null}
      {review === undefined ? null : (
        <>
          <p>
            {review.areas.length} matching {review.areas.length === 1 ? 'range' : 'ranges'}. Keep the source font and
            width.
          </p>
          <ol>
            {review.areas.map((area) => {
              const { hit: item } = area
              return (
                <li key={item.runId + '/' + item.start}>
                  <button type="button" onClick={() => highlight(area)}>
                    Page {item.page} · {item.start}–{item.end} · {item.text} · {item.font} {item.size} pt ·{' '}
                    {item.advance} pt wide
                  </button>
                  {review.plan.policy === 'next' ? (
                    <button
                      type="button"
                      onClick={() => {
                        clear()
                        begin({ revision, from: { runId: item.runId, offset: item.end } })
                      }}
                    >
                      Skip this match
                    </button>
                  ) : null}
                </li>
              )
            })}
          </ol>
          <button type="button" disabled={!ready} onClick={apply}>
            Replace {review.plan.policy}
          </button>
        </>
      )}
    </>
  )
}

function Range({ host, revision, page }: Props): ReactNode {
  const [item, show] = useState<typeof source.Type | null>()
  const [error, showError] = useState<string>()
  const [start, from] = useState('0')
  const [end, to] = useState('')
  const [replacement, replace] = useState('')
  const [load] = useState(() => () => {
    const place = { id: host.view().id, what: 'object', place: 'pdf.runs ' + page }
    return beginWith(
      asked(() => host.ask('fetch', place, runs)),
      (result) => {
        const found = result.objects[0]
        if (result.revision !== revision || (found !== undefined && found.pdf.page !== page)) {
          showError('This page changed. Reopen the panel.')
          return
        }
        show(found ?? null)
        if (found !== undefined) to(String(found.pdf.run.text.length))
      },
      ({ message }) => showError(message),
    )
  })
  const { role, ready } = useRead(host, (v) => ({
    role: v.role,
    ready: v.waiting === 0 && v.connected && v.revision === revision,
  }))
  const canEdit = (role === 'owner' || role === 'editor') && host.canDo?.('editText')
  const change = () => {
    if (!item) return
    const parsed = readAs(EditText, { runId: item.id, revision, start: Number(start), end: Number(end), replacement })
    if (
      Result.isFailure(parsed) ||
      start === '' ||
      parsed.success.start >= parsed.success.end ||
      parsed.success.end > item.pdf.run.text.length
    ) {
      showError('Choose a nonempty range and enter printable ASCII characters.')
      return
    }
    if (replacement.length !== parsed.success.end - parsed.success.start) {
      showError('Keep the same character count.')
      return
    }
    showError(host.edit([{ edit: 'editText', ...parsed.success }], 'Edit imported PDF text', revision)?.refusal.message)
  }
  return (
    <div ref={load}>
      {item === undefined ? (
        error === undefined ? (
          <span role="status">Loading imported text…</span>
        ) : null
      ) : item === null ? (
        <span>No editable imported text on this page.</span>
      ) : (
        <>
          <label>
            Imported run <textarea rows={2} readOnly value={item.pdf.run.text} />
          </label>
          <span>
            {item.pdf.run.font} {item.pdf.run.size} pt
          </span>
          {canEdit ? (
            <>
              <label>
                Start offset{' '}
                <input
                  disabled={!ready}
                  type="number"
                  min={0}
                  max={item.pdf.run.text.length - 1}
                  value={start}
                  onChange={(e) => from(e.currentTarget.value)}
                />
              </label>
              <label>
                End offset{' '}
                <input
                  disabled={!ready}
                  type="number"
                  min={1}
                  max={item.pdf.run.text.length}
                  value={end}
                  onChange={(e) => to(e.currentTarget.value)}
                />
              </label>
              <label>
                New characters{' '}
                <input
                  type="text"
                  maxLength={4096}
                  disabled={!ready}
                  value={replacement}
                  onChange={(e) => replace(e.currentTarget.value)}
                />
              </label>
              <button type="button" disabled={!ready} onClick={change}>
                Edit range
              </button>
              <span>Count from zero. Exclude the end and preserve the original width.</span>
            </>
          ) : null}
        </>
      )}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </div>
  )
}
export function ImportedText(props: Props): ReactNode {
  const [open, toggle] = useState(false)
  const { host, page, revision, select } = props
  const role = useRead(host, (v) => v.role)
  const canReplace = (role === 'editor' || role === 'owner') && host.canDo?.('replaceText')
  return (
    <>
      <button
        type="button"
        aria-expanded={open}
        onClick={() => {
          if (open) select(undefined)
          toggle(!open)
        }}
      >
        Imported text
      </button>
      {open ? (
        <section className="pdf-story" aria-label="Imported PDF text">
          <Range key={revision + '/' + page} {...props} />
          {canReplace ? <ReviewChanges {...props} /> : null}
        </section>
      ) : null}
    </>
  )
}
