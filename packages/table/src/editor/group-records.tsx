import { useState, type ReactNode } from 'react'
import type { DurationUnit, RecordGroup, Subtotal } from '@office/core'
import { Press } from '@office/draw/editor'
import type { Definition } from '../model/records.ts'
import type { ContactValue } from '../model/contact.ts'
export function GroupRecords({
  fields,
  initialGroup,
  apply,
  close,
}: {
  readonly fields: Definition['fields']
  readonly initialGroup: RecordGroup | undefined
  readonly apply: (group: RecordGroup) => void
  readonly close: () => void
}): ReactNode {
  const [dimensions, set] = useState<readonly string[]>(initialGroup?.dimensions ?? [])
  const [duration, time] = useState(initialGroup?.duration ?? '')
  const measures = fields.filter((field) => field.kind === 'duration')
  return (
    <section className="ao-column-picker" aria-label="Group records">
      <strong>Group by</strong>
      <small>Select columns in order, starting with the outer group.</small>
      {fields.map(({ id, label }) => {
        const index = dimensions.indexOf(id)
        return (
          <label className="ao-grid-tools" key={id}>
            <input
              type="checkbox"
              aria-label={'Group by ' + label}
              checked={index !== -1}
              disabled={index === -1 && dimensions.length >= 32}
              onChange={() => set(index === -1 ? [...dimensions, id] : dimensions.filter((value) => value !== id))}
            />
            {label}
            {index === -1 ? null : <strong>{index + 1}</strong>}
          </label>
        )
      })}
      {measures.length === 0 ? null : (
        <label>
          Total duration
          <select
            className="ao-input"
            aria-label="Total duration"
            value={duration}
            onChange={(event) => time(event.currentTarget.value)}
          >
            <option value="">Count only</option>
            {measures.map(({ id, label }) => (
              <option key={id} value={id}>
                {label}
              </option>
            ))}
          </select>
        </label>
      )}
      <div className="ao-record-actions">
        <Press says="Cancel" onPress={close} />
        <Press
          says="Apply grouping"
          look="main"
          off={dimensions.length === 0}
          onPress={() => apply({ dimensions, ...(duration === '' ? {} : { duration }) })}
        />
      </div>
    </section>
  )
}
export function ElapsedUnits({
  unit,
  set,
}: {
  readonly unit: DurationUnit
  readonly set: (unit: DurationUnit) => void
}): ReactNode {
  return (
    <select
      className="ao-input"
      aria-label="Elapsed units"
      value={unit}
      onChange={(event) => {
        const value = event.currentTarget.value
        if (value === 'days' || value === 'hours' || value === 'seconds') set(value)
      }}
    >
      <option value="hours">Hours</option>
      <option value="days">Days</option>
      <option value="seconds">Seconds</option>
    </select>
  )
}
export function Subtotals({
  groups,
  cells,
}: {
  readonly groups: readonly Subtotal[]
  readonly cells: ReadonlyMap<string, ContactValue>
}) {
  return (
    <>
      {groups.map((g) => {
        const label = cells.get(g.field)?.display ?? 'Unset'
        const summary = label + ' · ' + String(g.count) + (g.elapsed === undefined ? '' : ' · ' + g.elapsed)
        return (
          <td key={g.field}>
            <span title={summary}>{summary}</span>
          </td>
        )
      })}
    </>
  )
}
