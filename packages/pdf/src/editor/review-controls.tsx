import { atLeast, isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { Schema } from 'effect'
import type { PdfDocument } from '../model/pdf-document.ts'
import { pdfPageAt } from '../model/page-request.ts'
type Host = FileHost<PdfDocument>
const state = Schema.Literals(['open', 'accepted', 'rejected', 'resolved'])
const thread = Schema.Struct({
  thread: Schema.String,
  annotation: Schema.String,
  state,
  kind: Schema.String,
  entries: Schema.Array(
    Schema.Struct({
      id: Schema.String,
      author: Schema.String,
      at: Schema.String,
      reply: Schema.optional(Schema.String),
      state,
      before: state,
    }),
  ).check(Schema.isMaxLength(64)),
})
const response = Schema.Struct({
  revision: Schema.Int,
  next: Schema.optional(Schema.String),
  objects: Schema.Array(Schema.Struct({ pdf: Schema.Struct({ review: thread }) })).check(Schema.isMaxLength(4)),
})
interface Props {
  readonly host: Host
  readonly revision: number
  readonly place: string
}
type Messages = ReadonlyMap<string, string>
interface Drafts {
  readonly messages: Messages
  readonly set: (id: string, text: string) => void
}
function Thread({
  host,
  revision,
  item,
  drafts,
}: {
  readonly host: Host
  readonly revision: number
  readonly item: typeof thread.Type
  readonly drafts: Drafts
}): ReactNode {
  const { role, ready } = useRead(host, (v) => ({
    role: v.role,
    ready: v.connected && v.waiting === 0 && revision === v.revision,
  }))
  const [selection, choose] = useState<typeof state.Type>()
  const next = selection ?? item.state
  const [warning, report] = useState<string>()
  const { annotation, entries } = item
  const reply = drafts.messages.get(item.thread) ?? ''
  function send(decision: boolean) {
    const message = reply.trim()
    const edit = decision
      ? { edit: 'reviewAnnotation', state: next, annotation, revision, ...(message === '' ? {} : { reply: message }) }
      : { edit: 'replyAnnotation', annotation, revision, reply: message }
    const issue = host.edit([edit], decision ? 'Review PDF annotation' : 'Reply to PDF annotation', revision)
    report(issue?.refusal.message)
    if (issue === undefined) drafts.set(item.thread, '')
  }
  const respond = atLeast(role, 'commenter') && host.canDo?.('replyAnnotation')
  const decide = atLeast(role, 'editor') && host.canDo?.('reviewAnnotation')
  return (
    <section aria-label={'Review of ' + annotation}>
      <strong>{item.kind + ' ' + annotation + ' · ' + item.state}</strong>
      <ol>
        {entries.map(({ id, at, author, reply, before, state }) => (
          <li key={id}>
            <b>{author}</b> <time dateTime={at}>{at}</time>
            {before === state ? null : <span>{before + ' → ' + state}</span>}
            {reply === undefined ? null : <p>{reply}</p>}
          </li>
        ))}
      </ol>
      {respond || decide ? (
        <fieldset disabled={!ready || entries.length >= 64}>
          {respond ? (
            <>
              <input
                aria-label={'Reply to ' + annotation}
                value={reply}
                maxLength={192}
                onChange={(event) => drafts.set(item.thread, event.currentTarget.value)}
              />
              <button type="button" disabled={reply.trim() === ''} onClick={() => send(false)}>
                Reply to {annotation}
              </button>
            </>
          ) : null}
          {decide ? (
            <>
              <select
                aria-label={'Review state for ' + annotation}
                value={next}
                onChange={(event) => choose(Schema.decodeUnknownSync(state)(event.currentTarget.value))}
              >
                {state.literals.map((name) => (
                  <option key={name} value={name}>
                    {name}
                  </option>
                ))}
              </select>
              <button type="button" disabled={next === item.state} onClick={() => send(true)}>
                Change state of {annotation}
              </button>
            </>
          ) : null}
        </fieldset>
      ) : null}
      {warning === undefined ? null : <span role="alert">{warning}</span>}
    </section>
  )
}
function Threads({ host, revision, place, drafts }: Props & { readonly drafts: Drafts }): ReactNode {
  const [items, show] = useState<typeof response.Type>()
  const [error, report] = useState<string>()
  const [busy, wait] = useState(false)
  async function read(current: () => boolean, prior?: typeof response.Type) {
    wait(true)
    report(undefined)
    try {
      const page = await host.ask(
        'fetch',
        { id: host.view().id, what: 'object', place, ...(prior?.next === undefined ? {} : { after: prior.next }) },
        response,
      )
      if (!current()) return
      if (page.revision !== revision) throw Error('The review has changed. Open this page again.')
      show({ ...page, objects: [...(prior?.objects ?? []), ...page.objects] })
    } catch (reason) {
      report(reason instanceof Error ? reason.message : 'Could not read reviews.')
    } finally {
      if (current()) wait(false)
    }
  }
  const [start] = useState(() => () => {
    let current = true
    void read(() => current)
    return () => {
      current = false
    }
  })
  return (
    <div ref={start}>
      <small>Imported author names are unverified.</small>
      {error === undefined ? null : <span role="alert">{error}</span>}
      {items?.objects.length === 0 ? <p>No annotations on this page.</p> : null}
      {items?.objects.map(({ pdf }) => (
        <Thread key={pdf.review.thread} item={pdf.review} host={host} revision={revision} drafts={drafts} />
      ))}
      {items?.next === undefined ? null : (
        <button type="button" disabled={busy} onClick={() => void read(() => host.view().revision === revision, items)}>
          More reviews
        </button>
      )}
    </div>
  )
}
export function ReviewControls({ host, revision, place }: Props): ReactNode {
  const [open, toggle] = useState(false)
  const [messages, write] = useState<Messages>(() => new Map())
  const request = pdfPageAt(place)
  if (
    isRefusal(request) ||
    'size' in request ||
    request.region !== undefined ||
    request.intent === 'print' ||
    (!host.canDo?.('replyAnnotation') && !host.canDo?.('reviewAnnotation'))
  )
    return null
  const set = (id: string, text: string) =>
    write((before) => {
      const updated = new Map(before)
      if (text === '') updated.delete(id)
      else updated.set(id, text)
      return updated
    })
  return (
    <>
      <button type="button" aria-expanded={open} onClick={() => toggle(!open)}>
        Review annotations
      </button>
      {open ? (
        <Threads
          key={revision}
          host={host}
          revision={revision}
          place={'pdf.reviews ' + request.page}
          drafts={{ messages, set }}
        />
      ) : null}
    </>
  )
}
