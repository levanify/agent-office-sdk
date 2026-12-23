import { useState } from 'react'
import type { RecordFilter, RecordRules } from '@office/core'
import { Press } from '@office/draw/editor'
import type { TableReader } from '../model/records.ts'
import { FilterRecords } from './filter-records.tsx'

function summary(table: TableReader, condition: RecordFilter): string {
  const describe = (term: RecordFilter['clauses'][number]): string => {
    if (!('field' in term)) return '(' + summary(table, term) + ')'
    const name = table.definition.fields.find((field) => field.id === term.field)?.label ?? term.field
    return name + ' is ' + (term.equals === null ? 'unset' : String(term.equals))
  }
  return condition.clauses.map(describe).join(condition.mode === 'all' ? ' and ' : ' or ')
}
export function RecordColors({
  table,
  columns,
  initialRules,
  apply,
  close,
}: {
  readonly table: TableReader
  readonly columns: readonly string[]
  readonly initialRules: RecordRules | undefined
  readonly apply: (rules: RecordRules | undefined) => void
  readonly close: () => void
}) {
  const [rules, set] = useState<RecordRules>(initialRules ?? [])
  const [active, edit] = useState<number>()
  const change = (index: number, next: RecordRules[number]) => {
    const copy = rules.slice()
    copy[index] = next
    set(copy)
  }
  const move = (index: number, step: number) => {
    const copy = rules.slice()
    const [item] = copy.splice(index, 1)
    if (item !== undefined) copy.splice(index + step, 0, item)
    set(copy)
  }
  if (active !== undefined) {
    const rule = rules[active]
    return (
      <FilterRecords
        table={table}
        columns={columns}
        initialFilter={rule?.when}
        apply={(when) => {
          change(active, { when, color: rule?.color ?? '#397ada' })
          edit(undefined)
        }}
        close={() => edit(undefined)}
      />
    )
  }
  return (
    <section className="ao-column-picker ao-record-colors" aria-label="Row colors">
      <strong>Row colors</strong>
      <small>The first matching rule wins. These rules last until you reload.</small>
      {rules.map(({ color, when }, index) => {
        const number = String(index + 1)
        return (
          <fieldset key={index}>
            <legend>Rule {number}</legend>
            <div>{summary(table, when)}</div>
            <div className="ao-grid-tools">
              <input
                type="color"
                aria-label={'Color ' + number}
                value={color}
                onChange={(event) => change(index, { when, color: event.currentTarget.value })}
              />
              <button
                type="button"
                disabled={index === 0}
                aria-label={'Move rule ' + number + ' up'}
                onClick={() => move(index, -1)}
              >
                ↑
              </button>
              <button
                type="button"
                disabled={index === rules.length - 1}
                aria-label={'Move rule ' + number + ' down'}
                onClick={() => move(index, 1)}
              >
                ↓
              </button>
              <button type="button" aria-label={'Edit rule ' + number} onClick={() => edit(index)}>
                Edit
              </button>
              <button
                type="button"
                aria-label={'Remove rule ' + number}
                onClick={() => set(rules.filter((_, i) => i !== index))}
              >
                Remove
              </button>
            </div>
          </fieldset>
        )
      })}
      <Press says="Add rule" off={rules.length >= 64} onPress={() => edit(rules.length)} />
      <div className="ao-record-actions">
        <Press says="Cancel" onPress={close} />
        <Press says="Apply colors" look="main" onPress={() => apply(rules.length === 0 ? undefined : rules)} />
      </div>
    </section>
  )
}
