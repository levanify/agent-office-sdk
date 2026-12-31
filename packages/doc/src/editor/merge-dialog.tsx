import { address, byDefault, actions } from '@office/core'
import { Press, Question, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { Schema } from 'effect'
import type { DocReader } from '../model/doc.ts'
import { fieldsOf, templateIn, unfillable } from '../model/template-slots.ts'
import { same, useCanEdit, useDocumentNow } from './answers-to-fields.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { recipientsIn } from './recipient-rows.ts'

const made = Schema.Struct({
  url: address('https?'),
  warningCount: byDefault(Schema.Finite, 0),
  notCheckable: byDefault(Schema.Finite, 0),
  mergeOutput: Schema.Struct({
    files: Schema.Array(Schema.Struct({ row: Schema.Finite })),
    refused: Schema.Array(Schema.Struct({ row: Schema.Finite, message: Schema.String })),
  }),
})
type Made = typeof made.Type
type Step =
  | { readonly kind: 'editing' | 'stopping' }
  | { readonly kind: 'making' | 'failed'; readonly requestId: string; readonly wish: string; readonly says?: string }
  | { readonly kind: 'done'; readonly reply: Made }
function readTemplate(doc: DocReader) {
  const template = templateIn(doc),
    asks = [
      template.slots.map(({ slot, filled, within }) => ({ slot, filled, within })),
      template.sections.map((s) => ({ name: s.name, rows: s.rows, fields: fieldsOf(s).map((f) => f.slot) })),
    ]
  return { template, asks, problem: (template.problems[0] ?? unfillable(doc)[0])?.says }
}
const wordsOf = (error: unknown): string => (error instanceof Error ? error.message : 'The files could not be made')
export function MergeDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const { host } = view,
    canEdit = useCanEdit(view),
    now = useDocumentNow(view, readTemplate),
    title = useRead(host, (file) => file.title),
    [asked] = useState(now.asks),
    [form, setForm] = useState({ text: '', by: '', name: title }),
    [step, go] = useState<Step>({ kind: 'editing' }),
    { columns, rows, problem } = recipientsIn(form.text, now.template),
    wrong = now.problem ?? problem,
    stale = !canEdit || !same(asked, now.asks),
    column = columns.indexOf(form.by),
    labels = rows.map(({ cells }) => cells[column < 0 ? 0 : column] ?? ''),
    busy = step.kind === 'making' || step.kind === 'stopping'
  const change = (more: Partial<typeof form>): void => {
    setForm({ ...form, ...more })
    go({ kind: 'editing' })
  }
  const make = async (): Promise<void> => {
    const { revision } = host.view(),
      wish = JSON.stringify({ ...form, revision }),
      requestId = step.kind === 'failed' && step.wish === wish ? step.requestId : crypto.randomUUID()
    const report = (error: unknown): void =>
      go((now) =>
        now.kind === 'making' && now.requestId === requestId
          ? { kind: 'failed', requestId, wish, says: wordsOf(error) }
          : now,
      )
    const mergeJob = {
      action: 'document.mailMerge' as const,
      requestId,
      revision,
      name: form.name.trim() === '' ? title : form.name,
      recipients: rows.map(({ values }, i) => ({ values, ...(column < 0 ? {} : { name: labels[i] ?? '' }) })),
    }
    go({ kind: 'making', requestId, wish })
    try {
      const reply = await host.ask('download', { id: host.view().id, format: 'office', mergeJob }, made)
      go((now) => (now.kind === 'making' && now.requestId === requestId ? { kind: 'done', reply } : now))
    } catch (error) {
      report(error)
    }
  }
  const stop = async (): Promise<void> => {
    if (step.kind !== 'making') return
    const { requestId, wish } = step,
      report = (error: unknown): void => go({ kind: 'failed', requestId, wish, says: wordsOf(error) })
    go({ kind: 'stopping' })
    try {
      const mergeJob = { action: 'document.cancelMerge', requestId }
      await host.ask('download', { id: host.view().id, format: 'office', mergeJob }, actions.download.reply)
      go({ kind: 'editing' })
    } catch (error) {
      report(error)
    }
  }
  const { slots, sections } = now.template
  return (
    <Question
      title="Merge recipients"
      onLeave={close}
      buttons={
        <>
          {step.kind === 'making' ? (
            <Press says="Stop" look="plain" onPress={() => void stop()} />
          ) : (
            <Press says="Close" look="plain" onPress={close} />
          )}
          <Press
            says="Make files"
            look="main"
            off={busy || stale || rows.length === 0 || wrong !== undefined || step.kind === 'done'}
            onPress={() => void make()}
          />
        </>
      }
    >
      <div className="ao-stack">
        <p className="ao-quiet">
          Paste rows from a sheet. Name the slots in the first row:{' '}
          {[
            ...new Set(slots.flatMap((s) => (s.within === undefined ? [s.slot.name] : []))),
            ...sections.map((s) => `${s.name}.…`),
          ].join(', ')}
        </p>
        <textarea
          className="ao-input"
          rows={6}
          aria-label="Recipients"
          spellCheck={false}
          value={form.text}
          disabled={busy}
          onChange={(event) => change({ text: event.currentTarget.value })}
        />
        <Chosen
          says="File names from"
          value={form.by}
          off={busy}
          options={[
            { value: '', says: 'Row number' },
            ...columns.filter((c) => c !== '').map((c) => ({ value: c, says: c })),
          ]}
          onChoose={(by) => change({ by })}
        />
        <Entry says="ZIP name" value={form.name} onChange={(name) => change({ name })} />
        {rows.length === 0 ? null : (
          <p>
            {rows.length} {rows.length === 1 ? 'recipient' : 'recipients'}
          </p>
        )}
        {wrong === undefined || (form.text === '' && problem === wrong) ? null : <p role="alert">{wrong}</p>}
        {stale ? <p role="alert">The document changed. Open Merge recipients again.</p> : null}
        {busy ? <p role="status">{step.kind === 'making' ? 'Making the files…' : 'Stopping…'}</p> : null}
        {step.kind === 'failed' ? <p role="alert">{step.says}</p> : null}
        {step.kind === 'done' ? (
          <>
            {step.reply.mergeOutput.refused.map(({ row, message }) => (
              <p key={row} role="alert">
                Row {row} ({labels[row - 1]}): {message}
              </p>
            ))}
            {step.reply.warningCount === 0 ? null : (
              <p role="alert">Linked numbers that are not current: {step.reply.warningCount}</p>
            )}
            {step.reply.notCheckable === 0 ? null : (
              <p role="alert">Linked numbers that could not be checked: {step.reply.notCheckable}</p>
            )}
            <a href={step.reply.url} referrerPolicy="no-referrer">
              Download {step.reply.mergeOutput.files.length}{' '}
              {step.reply.mergeOutput.files.length === 1 ? 'file' : 'files'}
            </a>
          </>
        ) : null}
      </div>
    </Question>
  )
}
