import { useState, type ReactNode } from 'react'
import { isRefusal, type EditCommand, type RecordGrid } from '@office/core'
import { BarcodeScan } from './barcode-scan.tsx'
import { ScalarInput, details } from './scalar-input.tsx'
import { Press } from '@office/draw/editor'
import type { Row, TableReader } from '../model/records.ts'
import type { addRecord } from '../edits/contacts/add-record.ts'
import type { setField } from '../edits/records/set-field.ts'
import type { deleteRecord } from '../edits/records/delete-record.ts'

type Edit = EditCommand<typeof addRecord | typeof setField | typeof deleteRecord>
interface Form {
  readonly layout: RecordGrid
  readonly table: TableReader
  readonly initialRow: Row | undefined
  readonly can: (edit: string) => boolean
  readonly send: (edits: readonly Edit[], says: string) => string | undefined
  readonly close: () => void
}
interface Draft {
  readonly before: string | null
  readonly display: string | null
}
export function ContactForm({ layout, table, initialRow, can, send, close }: Form): ReactNode {
  const { fields, id } = table.definition
  const [drafts, setDrafts] = useState<ReadonlyMap<string, Draft>>(() => new Map())
  const [issue, setIssue] = useState<string>()
  const [pendingDelete, confirm] = useState<Row>()
  const current = initialRow === undefined ? undefined : table.rows.get(initialRow.id)
  const deleted = initialRow !== undefined && current === undefined
  const deleting = pendingDelete !== undefined && pendingDelete === current
  const saved = new Map<string, string | null>(
    (current ?? initialRow)?.values.map(({ field, display }) => [field, display]),
  )
  const conflicts = new Map<string, string>()
  const entries = fields.map(({ id: field, label }) => {
    const latest = saved.get(field) ?? null
    const pending = drafts.get(field)
    if (pending === undefined) return { field, display: latest }
    if (latest !== pending.before && latest !== pending.display) conflicts.set(field, label)
    return { field, display: pending.display }
  })
  const stale = deleted || conflicts.size !== 0
  const write = can(initialRow === undefined ? 'addRecord' : 'setField')
  const remove = can('deleteRecord')
  const checked = table.schema.row(entries)
  const done = (edits: readonly Edit[], message: string) => {
    const error = edits.length === 0 ? undefined : send(edits, message)
    if (error === undefined) close()
    else setIssue(error)
  }
  const save = () => {
    if (!write || stale) return
    if (isRefusal(checked)) {
      const bad = fields.find((f, i) => {
        const value = entries[i]?.display
        return value === undefined || value === null ? f.required : !table.schema.accepts(f.id, value)
      })
      setIssue(bad === undefined ? checked.message : 'Check ' + bad.label + '. Enter a valid ' + bad.kind + ' value.')
      return
    }
    if (initialRow === undefined) done([{ edit: 'addRecord', table: id, values: entries }], 'Add contact')
    else {
      done(
        entries
          .filter(({ field, display }) => (saved.get(field) ?? null) !== display)
          .map((cell) => ({ edit: 'setField', record: initialRow.id, table: id, ...cell })),
        'Update contact',
      )
    }
  }
  const reload = () => {
    const remaining = new Map(drafts)
    for (const field of conflicts.keys()) remaining.delete(field)
    setDrafts(remaining)
    confirm(undefined)
    setIssue(undefined)
  }
  const sections =
    initialRow === undefined
      ? [{ label: '', fields: fields.map((field) => field.id) }]
      : (layout.detail?.sections ?? [{ label: '', fields: layout.columns }])
  const indexed = new Map<string, number>(fields.map((field, i) => [field.id, i]))
  return (
    <aside aria-label="Contact details" className="ao-record-form">
      <h2>{initialRow === undefined ? 'New contact' : 'Contact details'}</h2>
      {sections.map((section) => (
        <div key={section.label}>
          {section.label === '' ? null : <h3>{section.label}</h3>}
          {section.fields.map((id) => {
            const i = indexed.get(id)
            if (i === undefined) return null
            const field = fields[i]
            if (field === undefined) return null
            const value = entries[i]?.display ?? null
            const normalized = isRefusal(checked) ? undefined : checked[i]?.value
            const change = (value: string | null) => {
              const next = new Map(drafts)
              const before = saved.get(field.id) ?? null
              if (value === before) next.delete(field.id)
              else next.set(field.id, { before, display: value })
              setDrafts(next)
              setIssue(undefined)
            }
            return (
              <div key={field.id} className="ao-record-value">
                <label>
                  {field.label}
                  <small>
                    {details(field)}
                    {field.required ? ' · required' : ''}
                  </small>
                  <ScalarInput field={field} disabled={!write || stale} value={value} change={change} />
                </label>
                {field.kind === 'barcode' && write && !stale ? (
                  <BarcodeScan label={field.label} change={change} />
                ) : null}
                {normalized === undefined || normalized === null || normalized === value ? null : (
                  <small>{String(normalized)}</small>
                )}
                {!field.required && write && !stale && value !== null ? (
                  <button type="button" aria-label={'Clear ' + field.label} onClick={() => change(null)}>
                    Clear
                  </button>
                ) : null}
              </div>
            )
          })}
        </div>
      ))}
      {stale ? (
        <div role="alert">
          {current === undefined ? (
            'This contact was deleted.'
          ) : (
            <>
              Another editor changed {Array.from(conflicts.values()).join(', ')}. Reload these fields before saving.{' '}
              <Press says="Reload contact" onPress={reload} />
            </>
          )}
        </div>
      ) : null}
      {issue === undefined ? null : <p role="alert">{issue}</p>}
      {remove && !stale && initialRow !== undefined ? (
        <div className="ao-record-actions">
          {deleting ? (
            <>
              <Press says="Keep contact" onPress={() => confirm(undefined)} />
              <Press
                says="Confirm deletion"
                onPress={() => done([{ edit: 'deleteRecord', table: id, record: initialRow.id }], 'Delete contact')}
              />
            </>
          ) : (
            <Press says="Delete contact" onPress={() => confirm(current)} />
          )}
        </div>
      ) : null}
      <div className="ao-record-actions">
        <Press says={write ? 'Cancel' : 'Close'} onPress={close} />
        {write ? <Press says="Save contact" look="main" off={stale || deleting} onPress={save} /> : null}
      </div>
    </aside>
  )
}
