import { useState, type ReactNode } from 'react'
import { isRefusal, type EditCommand } from '@office/core'
import { Press } from '@office/draw/editor'
import type { Row, TableReader } from '../model/records.ts'
import type { addRecord } from '../edits/contacts/add-record.ts'
import type { setField } from '../edits/records/set-field.ts'
import type { deleteRecord } from '../edits/records/delete-record.ts'

type Edit = EditCommand<typeof addRecord | typeof setField | typeof deleteRecord>
interface Form {
  readonly table: TableReader
  readonly initialRow: Row | undefined
  readonly can: (edit: string) => boolean
  readonly send: (edits: readonly Edit[], says: string) => string | undefined
  readonly close: () => void
}
function displays(row?: Row) {
  return new Map<string, string | null>(row?.values.map(({ field, display }) => [field, display]))
}
export function ContactForm({ table, initialRow, can, send, close }: Form): ReactNode {
  const { fields, id } = table.definition
  const [start, setStart] = useState(initialRow)
  const [values, setValues] = useState(() => displays(initialRow))
  const [issue, setIssue] = useState<string>()
  const [deleting, setDeleting] = useState(false)
  const current = start === undefined ? undefined : table.rows.get(start.id)
  const stale = JSON.stringify(current) !== JSON.stringify(start)
  const write = can(start === undefined ? 'addRecord' : 'setField')
  const remove = can('deleteRecord')
  const entries = fields.map(({ id: field }) => ({ field, display: values.get(field) ?? null }))
  const checked = table.schema.row(entries)
  const done = (edits: readonly Edit[], message: string) => {
    const error = edits.length === 0 ? undefined : send(edits, message)
    if (error === undefined) close()
    else setIssue(error)
  }
  const save = () => {
    if (!write || stale) return
    if (isRefusal(checked)) {
      const bad = fields.find((f) => {
        const value = values.get(f.id)
        return value === undefined || value === null ? f.required : !table.schema.accepts(f.id, value)
      })
      setIssue(bad === undefined ? checked.message : 'Check ' + bad.label + '. Enter a valid ' + bad.kind + ' value.')
      return
    }
    if (start === undefined) done([{ edit: 'addRecord', table: id, values: entries }], 'Add contact')
    else {
      const was = displays(start)
      done(
        entries
          .filter(({ field, display }) => was.get(field) !== display)
          .map((cell) => ({ edit: 'setField', record: start.id, table: id, ...cell })),
        'Update contact',
      )
    }
  }
  const reload = () => {
    if (current === undefined) return
    setValues(displays(current))
    setStart(current)
    setDeleting(false)
    setIssue(undefined)
  }
  return (
    <aside aria-label="Contact details" className="ao-record-form">
      <h2>{start === undefined ? 'New contact' : 'Contact details'}</h2>
      {fields.map((field, i) => {
        const value = values.get(field.id) ?? null
        const normalized = isRefusal(checked) ? undefined : checked[i]?.value
        const change = (value: string | null) => {
          setValues(new Map(values).set(field.id, value))
          setIssue(undefined)
        }
        return (
          <div key={field.id} className="ao-record-value">
            <label>
              {field.label}
              <small>
                {field.kind}
                {field.required ? ' · required' : ''}
              </small>
              <textarea
                aria-label={field.label}
                className="ao-input"
                rows={1}
                disabled={!write || stale}
                value={value ?? ''}
                maxLength={32767}
                onChange={(event) => change(event.currentTarget.value)}
              />
            </label>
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
      {stale ? (
        <div role="alert">
          {current === undefined ? (
            'This contact was deleted.'
          ) : (
            <>
              This contact changed. Reload it before saving. <Press says="Reload contact" onPress={reload} />
            </>
          )}
        </div>
      ) : null}
      {issue === undefined ? null : <p role="alert">{issue}</p>}
      {remove && !stale && start !== undefined ? (
        <div className="ao-record-actions">
          {deleting ? (
            <>
              <Press says="Keep contact" onPress={() => setDeleting(false)} />
              <Press
                says="Confirm deletion"
                onPress={() => done([{ edit: 'deleteRecord', table: id, record: start.id }], 'Delete contact')}
              />
            </>
          ) : (
            <Press says="Delete contact" onPress={() => setDeleting(true)} />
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
