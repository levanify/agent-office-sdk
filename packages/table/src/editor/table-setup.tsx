import { useState, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { EditCommand } from '@office/core'
import type { createTable } from '../edits/scalars/create-table.ts'
import { ScalarSettings, all, simple, withKind, type Field } from './scalar-settings.tsx'

type Create = EditCommand<typeof createTable>

const initial: readonly Field[] = [
  { id: 'f_1', label: 'Name', kind: 'text', required: true },
  { id: 'f_2', label: 'Email', kind: 'email', required: false },
  { id: 'f_3', label: 'Phone', kind: 'phone', required: false },
  { id: 'f_4', label: 'Website', kind: 'url', required: false },
]
export function TableSetup({
  onCreate,
  onCancel,
  scalarFields,
}: {
  readonly scalarFields: boolean
  readonly onCreate: (edit: Create) => string | undefined
  readonly onCancel: () => void
}): ReactNode {
  const choices = scalarFields ? all : simple
  const [label, setLabel] = useState('Contacts')
  const [fields, setFields] = useState(initial)
  const [problem, setProblem] = useState<string>()
  const replace = (field: Field) => setFields(fields.map((item) => (item.id === field.id ? field : item)))
  const create = () => {
    if (label.trim() === '' || fields.some((item) => item.label.trim() === '')) {
      setProblem('Name the table and every field.')
      return
    }
    setProblem(onCreate({ edit: 'createTable', label, fields }))
  }
  return (
    <section className="ao-record-form" aria-label="New contact table">
      <h2>New table</h2>
      <label>
        Table name
        <input
          className="ao-input"
          maxLength={256}
          value={label}
          onChange={(event) => setLabel(event.currentTarget.value)}
        />
      </label>
      <h3>Fields</h3>
      {fields.map((field, i) => {
        const title = 'Field ' + String(i + 1)
        return (
          <div key={field.id} className="ao-record-field">
            <input
              className="ao-input"
              maxLength={256}
              aria-label={title + ' name'}
              value={field.label}
              onChange={(event) => replace({ ...field, label: event.currentTarget.value })}
            />
            <select
              className="ao-input"
              aria-label={title + ' type'}
              value={field.kind}
              onChange={(event) => {
                const kind = choices.find((item) => item === event.currentTarget.value)
                if (kind !== undefined) replace(withKind(field, kind))
              }}
            >
              {choices.map((item) => (
                <option key={item} value={item}>
                  {item === 'url' ? 'URL' : item}
                </option>
              ))}
            </select>
            <label>
              <input
                type="checkbox"
                checked={field.required}
                aria-label={title + ' required'}
                onChange={(event) => replace({ ...field, required: event.currentTarget.checked })}
              />
              Required
            </label>
            <button
              type="button"
              aria-label={'Remove field ' + String(i + 1)}
              disabled={fields.length === 1}
              onClick={() => setFields(fields.filter((item) => item !== field))}
            >
              ×
            </button>
            <ScalarSettings field={field} replace={replace} />
          </div>
        )
      })}
      <Press
        says="Add field"
        icon="plus"
        onPress={() => {
          const id = 'f_' + String(Number(fields.at(-1)?.id.slice(2) ?? '0') + 1)
          setFields([...fields, { id, label: '', kind: 'text', required: false }])
        }}
      />
      {problem === undefined ? null : <p role="alert">{problem}</p>}
      <div className="ao-record-actions">
        <Press says="Cancel" onPress={onCancel} />
        <Press says="Create table" onPress={create} look="main" />
      </div>
    </section>
  )
}
