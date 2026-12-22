import { useState, type ReactNode } from 'react'
import { isRefusal, type RecordFilter } from '@office/core'
import { Press } from '@office/draw/editor'
import type { TableReader, Definition } from '../model/records.ts'
import { query, type RecordView } from '../read/query.ts'

type Term = RecordFilter['clauses'][number]
type Condition = Extract<Term, { readonly field: string }>
type Option = Condition['equals']
interface Data {
  readonly fields: Definition['fields']
  readonly rows: readonly RecordView[]
}
function valueLabel(value: Option, display: string | null) {
  if (value === null) return 'Unset'
  if (typeof value === 'boolean') return value ? 'Yes' : 'No'
  if (display === '') return 'Empty text'
  if (display === 'Unset' || display === 'Empty text') return '"' + display + '"'
  return display ?? String(value)
}
function Test({
  data,
  number,
  condition,
  update,
  remove,
}: {
  readonly data: Data
  readonly number: string
  readonly condition: Condition
  readonly update: (condition: Condition) => void
  readonly remove: (() => void) | undefined
}): ReactNode {
  const { field, equals } = condition
  const values = new Map<Option, string>([[null, 'Unset']])
  for (const row of data.rows) {
    const cell = row.cells.find((cell) => cell.field === field)
    if (cell !== undefined && !values.has(cell.value)) values.set(cell.value, valueLabel(cell.value, cell.display))
  }
  if (!values.has(equals)) values.set(equals, String(equals))
  const options = Array.from(values)
  return (
    <div className="ao-grid-tools">
      <select
        className="ao-input"
        aria-label={'Filter field ' + number}
        value={field}
        onChange={(event) => update({ field: event.currentTarget.value, equals: null })}
      >
        {data.fields.map((f) => (
          <option key={f.id} value={f.id}>
            {f.label}
          </option>
        ))}
      </select>
      <span>is</span>
      <select
        className="ao-input"
        aria-label={'Filter value ' + number}
        value={options.findIndex(([value]) => value === equals)}
        onChange={(event) => update({ field, equals: options[Number(event.currentTarget.value)]?.[0] ?? null })}
      >
        {options.map(([, label], i) => (
          <option key={i} value={i}>
            {label}
          </option>
        ))}
      </select>
      {remove === undefined ? null : (
        <button type="button" aria-label={'Remove condition ' + number} onClick={remove}>
          ×
        </button>
      )}
    </div>
  )
}
function mode(value: string) {
  return value === 'any' ? 'any' : 'all'
}
function Match({
  title,
  value,
  change,
}: {
  readonly title: string
  readonly value: RecordFilter['mode']
  readonly change: (value: RecordFilter['mode']) => void
}) {
  return (
    <label>
      Match
      <select
        aria-label={title}
        className="ao-input"
        value={value}
        onChange={(event) => change(mode(event.currentTarget.value))}
      >
        <option value="all">All</option>
        <option value="any">Any</option>
      </select>
    </label>
  )
}
export function FilterRecords({
  table,
  initialFilter,
  columns,
  apply,
  close,
}: {
  readonly table: TableReader
  readonly columns?: readonly string[]
  readonly initialFilter: RecordFilter | undefined
  readonly apply: (next: RecordFilter) => void
  readonly close: () => void
}): ReactNode {
  const fields = table.definition.fields.filter((f) => columns === undefined || columns.includes(f.id))
  const blank = { field: fields[0]?.id ?? '', equals: null }
  const [draft, set] = useState<RecordFilter>(initialFilter ?? { mode: 'all', clauses: [blank] })
  const rows = query(table, {})
  if (isRefusal(rows)) return <p role="alert">{rows.message}</p>
  const data = { fields, rows }
  const change = (clauses: RecordFilter['clauses']) => set({ ...draft, clauses })
  const terms = draft.clauses
  return (
    <section className="ao-column-picker ao-filter-picker" aria-label="Filter records">
      <Match title="Match conditions" value={draft.mode} change={(mode) => set({ ...draft, mode })} />
      {terms.map((term, i) => {
        const number = String(i + 1)
        const update = (next: Term) => change(terms.map((other, j) => (i === j ? next : other)))
        const remove = terms.length === 1 ? undefined : () => change(terms.filter((_, j) => i !== j))
        if ('field' in term)
          return <Test key={i} data={data} number={number} condition={term} update={update} remove={remove} />
        const tests = term.clauses
        return (
          <fieldset key={i}>
            <Match title={'Match group ' + number} value={term.mode} change={(mode) => update({ ...term, mode })} />
            {tests.map((test, k) => (
              <Test
                key={k}
                data={data}
                number={number + '.' + String(k + 1)}
                condition={test}
                update={(next) => update({ ...term, clauses: tests.map((prior, j) => (j === k ? next : prior)) })}
                remove={
                  tests.length === 1 ? remove : () => update({ ...term, clauses: tests.filter((_, j) => k !== j) })
                }
              />
            ))}
            <Press
              says={'Add to group ' + number}
              off={tests.length === 64}
              onPress={() => update({ ...term, clauses: [...tests, blank] })}
            />
          </fieldset>
        )
      })}
      <div className="ao-grid-tools">
        <Press says="Add condition" off={terms.length === 64} onPress={() => change([...terms, blank])} />
        <Press
          says="Add group"
          off={terms.length === 64}
          onPress={() => change([...terms, { mode: draft.mode === 'all' ? 'any' : 'all', clauses: [blank] }])}
        />
      </div>
      <div className="ao-record-actions">
        <Press says="Cancel" onPress={close} />
        <Press
          says={columns === undefined ? 'Apply filters' : 'Use conditions'}
          look="main"
          onPress={() => apply(draft)}
        />
      </div>
    </section>
  )
}
