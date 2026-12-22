import { useState, type ReactNode } from 'react'
import type { EditCommand } from '@office/core'
import { Press } from '@office/draw/editor'
import type { renameOption } from '../edits/records/rename-option.ts'
import type { TableReader, Definition } from '../model/records.ts'

export type Choice = Extract<Definition['fields'][number], { readonly kind: 'choice' }>
export function ChoiceLabels({
  table,
  initial,
  save,
  close,
}: {
  readonly table: TableReader
  readonly initial: Choice
  readonly save: (edits: readonly EditCommand<typeof renameOption>[]) => string | undefined
  readonly close: () => void
}): ReactNode {
  const [options, set] = useState(initial.options.map(({ id, label }) => ({ id, label: String(label) })))
  const [issue, warn] = useState<string>()
  const current = table.definition.fields.find((field) => field.id === initial.id)
  const stale = JSON.stringify(current) !== JSON.stringify(initial)
  const submit = () => {
    if (stale) return
    if (options.some((option) => option.label.trim() === '')) return warn('Name every option.')
    const edits = options.flatMap(({ id, label }, i) =>
      label === initial.options[i]?.label
        ? []
        : [{ edit: 'renameOption', table: table.definition.id, field: initial.id, option: id, label } as const],
    )
    const error = edits.length === 0 ? undefined : save(edits)
    if (error === undefined) close()
    else warn(error)
  }
  return (
    <aside aria-label="Choice labels" className="ao-record-form">
      <h2>{initial.label}</h2>
      {options.map(({ id, label }, i) => (
        <label key={id}>
          Option {i + 1}
          <input
            className="ao-input"
            value={label}
            maxLength={256}
            disabled={stale}
            onChange={(event) =>
              set(options.map((item) => (item.id === id ? { id, label: event.currentTarget.value } : item)))
            }
          />
        </label>
      ))}
      {stale ? (
        <p role="alert">Choices changed. Reopen this panel to review them.</p>
      ) : issue === undefined ? null : (
        <p role="alert">{issue}</p>
      )}
      <div className="ao-record-actions">
        <Press says="Cancel" onPress={close} />
        <Press says="Save labels" look="main" onPress={submit} off={stale} />
      </div>
    </aside>
  )
}
