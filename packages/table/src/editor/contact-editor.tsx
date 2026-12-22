import { useState, type ReactNode } from 'react'
import { atLeast, isRefusal, type FileHost, type FileView } from '@office/core'
import { IconPress, Press, useRead } from '@office/draw/editor'
import { query, type Query } from '../read/query.ts'
import { ChoiceLabels, type Choice } from './choice-labels.tsx'
import { details } from './scalar-input.tsx'
import { type BaseReader, type Row, type TableReader } from '../model/records.ts'
import { TableSetup } from './table-setup.tsx'
import { ContactForm } from './contact-form.tsx'

type Host = FileHost<BaseReader>
type Panel =
  | { readonly kind: 'options'; readonly table: string; readonly field: Choice }
  | { readonly kind: 'schema' }
  | { readonly kind: 'record'; readonly row: Row | undefined; readonly table: string }
export function ContactEditor({
  host,
  scalarFields = false,
}: {
  readonly host: Host
  readonly scalarFields?: boolean
}): ReactNode {
  const { view, tables } = useRead(host, (view) => ({
    view,
    tables: Array.from(view.reader.tables.values(), ({ definition, schema, rows }) => ({
      definition,
      schema,
      rows: new Map(rows),
    })),
  }))
  return <Records scalarFields={scalarFields} key={view.goTo?.turn ?? 0} view={view} tables={tables} host={host} />
}

function Records({
  host,
  view,
  tables,
  scalarFields,
}: {
  readonly host: Host
  readonly view: FileView<BaseReader>
  readonly scalarFields: boolean
  readonly tables: readonly TableReader[]
}): ReactNode {
  const [destination, record] = view.goTo?.place.split('/') ?? []
  const [selected, select] = useState(destination)
  const table = tables.find((item) => item.definition.id === selected) ?? tables[0]
  const [panel, show] = useState<Panel | undefined>(() => {
    if (table === undefined || record === undefined) return undefined
    const row = Array.from(table.rows.values()).find((row) => row.id === record)
    return row === undefined ? undefined : { kind: 'record', table: table.definition.id, row }
  })
  const editor = atLeast(view.role, 'editor')
  const can = (edit: string) => editor && host.canDo?.(edit) === true
  const close = () => show(undefined)
  const showTable = (id: string) => {
    select(id)
    host.here(id)
    close()
  }
  const showContact = (row?: Row) => {
    if (table === undefined) return
    const id = table.definition.id
    host.here(row === undefined ? id : id + '/' + row.id)
    show({ kind: 'record', table: id, row })
  }
  return (
    <section className="ao-records" aria-label="Contact tables">
      <div className="ao-record-bar">
        <strong>Contacts</strong>
        {table === undefined ? null : (
          <select
            className="ao-input"
            aria-label="Choose a table"
            value={table.definition.id}
            disabled={panel !== undefined}
            onChange={(event) => showTable(event.currentTarget.value)}
          >
            {tables.map(({ definition: { id, label } }) => (
              <option key={id} value={id}>
                {label}
              </option>
            ))}
          </select>
        )}
        {can('createTable') ? (
          <Press icon="plus" says="New table" off={panel !== undefined} onPress={() => show({ kind: 'schema' })} />
        ) : null}
        {editor ? (
          <>
            <IconPress
              icon="undo"
              says="Undo"
              off={!view.canUndo || panel !== undefined}
              onPress={() => {
                void host.undo()
              }}
            />
            <IconPress
              icon="redo"
              says="Redo"
              off={!view.canRedo || panel !== undefined}
              onPress={() => {
                void host.redo()
              }}
            />
          </>
        ) : null}
        <span className="ao-spread" />
        {table === undefined ? null : (
          <span>
            {table.rows.size} {table.rows.size === 1 ? 'contact' : 'contacts'}
          </span>
        )}
        {table !== undefined && can('addRecord') ? (
          <Press says="Add contact" icon="plus" look="main" off={panel !== undefined} onPress={() => showContact()} />
        ) : null}
      </div>
      <div className="ao-record-space">
        {table === undefined ? (
          <div className="ao-record-empty">
            <h2>No tables yet</h2>
            {can('createTable') ? <p>Choose New table to set up your first list.</p> : null}
          </div>
        ) : (
          <Grid
            key={table.definition.id}
            rename={
              can('renameOption') ? (field) => show({ kind: 'options', field, table: table.definition.id }) : undefined
            }
            table={table}
            editable={can('setField') || can('deleteRecord')}
            active={panel?.kind === 'record' ? panel.row?.id : undefined}
            choose={showContact}
            busy={panel !== undefined}
          />
        )}
        {panel?.kind === 'schema' && can('createTable') ? (
          <TableSetup
            scalarFields={scalarFields}
            onCancel={close}
            onCreate={(edit) => {
              const error = host.edit([edit], 'Create contact table')
              if (error !== undefined) return error.refusal.message
              const id = Array.from(host.view().reader.tables.keys()).at(-1)
              if (id !== undefined) showTable(id)
              return undefined
            }}
          />
        ) : null}
        {panel?.kind === 'options' &&
        table !== undefined &&
        panel.table === table.definition.id &&
        can('renameOption') ? (
          <ChoiceLabels
            table={table}
            initial={panel.field}
            close={close}
            save={(edits) => host.edit(edits, 'Rename options', view.revision)?.refusal.message}
          />
        ) : null}
        {panel?.kind === 'record' && table !== undefined && panel.table === table.definition.id ? (
          <ContactForm
            key={panel.row?.id ?? 'new'}
            table={table}
            initialRow={panel.row}
            close={close}
            can={can}
            send={(edits, says) => host.edit(edits, says, view.revision)?.refusal.message}
          />
        ) : null}
      </div>
    </section>
  )
}

interface GridProps {
  readonly table: TableReader
  readonly rename: ((field: Choice) => void) | undefined
  readonly editable: boolean
  readonly busy: boolean
  readonly active: string | undefined
  readonly choose: (row: Row) => void
}
function Grid({ table, editable, busy, active, choose, rename }: GridProps) {
  const [order, sort] = useState<NonNullable<Query['order']>>([])
  const sorted = query(table, { order })
  if (isRefusal(sorted)) return <p role="alert">{sorted.message}</p>
  const rows = new Map(Array.from(table.rows.values(), (row) => [String(row.id), row]))
  const toggle = (field: string) => {
    const current = order.find((key) => key.field === field)
    if (current === undefined) sort([...order, { field, direction: 'asc' }])
    else if (current.direction === 'asc')
      sort(order.map((key) => (key.field === field ? { field, direction: 'desc' } : key)))
    else sort(order.filter((key) => key.field !== field))
  }

  const { label, fields } = table.definition
  return (
    <div className="ao-record-grid">
      <table aria-label={label}>
        <thead>
          <tr>
            <th scope="col">Contact</th>
            {fields.map((field) => (
              <th
                key={field.id}
                scope="col"
                aria-sort={
                  order[0]?.field !== field.id ? undefined : order[0].direction === 'asc' ? 'ascending' : 'descending'
                }
              >
                <button type="button" title={'Sort ' + field.label} onClick={() => toggle(field.id)}>
                  {field.label}
                  {order.map(({ field: id, direction }, index) =>
                    id === field.id ? (
                      <span key={id}>
                        {direction === 'asc' ? ' ↑' : ' ↓'}
                        {index + 1}
                      </span>
                    ) : null,
                  )}
                </button>
                {field.kind === 'choice' && rename !== undefined ? (
                  <button
                    type="button"
                    disabled={busy}
                    aria-label={'Rename ' + field.label + ' options'}
                    onClick={() => rename(field)}
                  >
                    Labels
                  </button>
                ) : null}
                <small aria-hidden="true">
                  {details(field)}
                  {field.required ? ' · required' : ''}
                </small>
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {sorted.map(({ id, cells }, i) => {
            const row = rows.get(id)
            if (row === undefined) throw Error('Missing sorted row')
            const name = cells.find((cell) => cell.display !== null && cell.display !== '')?.display ?? String(i + 1)
            return (
              <tr key={row.id} data-selected={active === row.id}>
                <td>
                  <button
                    type="button"
                    disabled={busy}
                    aria-label={(editable ? 'Edit ' : 'View ') + name}
                    onClick={() => choose(row)}
                  >
                    {editable ? 'Edit' : 'View'}
                  </button>
                </td>
                {cells.map(({ field, display, value }) => (
                  <td key={field}>
                    <span>{display ?? '—'}</span>
                    {value === display || value === null ? null : <small>{String(value)}</small>}
                  </td>
                ))}
              </tr>
            )
          })}
        </tbody>
      </table>
      {table.rows.size === 0 ? <p className="ao-record-empty">No contacts in this table.</p> : null}
    </div>
  )
}
