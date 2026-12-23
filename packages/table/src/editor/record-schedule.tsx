import { DateAxis } from './date-axis.tsx'
import { GanttTasks } from './gantt-tasks.tsx'
import { useState, type DragEvent } from 'react'
import { isRefusal, refuse, type RecordSchedule, type ScheduleWindow } from '@office/core'
import { Press } from '@office/draw/editor'
import { day, format } from '../model/intervals.ts'
import { type TableReader, type Row } from '../model/records.ts'
import { projectSchedule } from '../read/project-schedule.ts'
import type { Projection } from './record-projection.ts'
type Item = RecordSchedule['entries'][number]
type Mode = ScheduleWindow['mode']
interface Selected {
  readonly record: string
  readonly revision: number
}
export function dateFields(table: TableReader, columns: readonly string[]) {
  return table.definition.fields.filter((field) => field.kind === 'date' && columns.includes(field.id))
}
function initialRange(table: TableReader, field: string) {
  const index = table.definition.fields.findIndex((f) => f.id === field)
  let earliest: string | undefined
  for (const row of table.rows.values()) {
    const value = row.values[index]?.display
    if (value !== undefined && value !== null && (earliest === undefined || value < earliest)) earliest = value
  }
  if (earliest === undefined) return { from: '', through: '' }
  return { from: earliest, through: format((day(earliest) ?? 0) + 13) ?? '9999-12-31' }
}
function zoneDay(timeZone: string, utc: string) {
  try {
    return new Intl.DateTimeFormat('sv-SE', {
      timeZone,
      calendar: 'iso8601',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
    }).format(new Date(utc + 'Z'))
  } catch (error) {
    if (!(error instanceof RangeError)) throw error
    return refuse('invalid', 'Choose a valid time zone and instant')
  }
}
export function ScheduleView({
  table,
  columns,
  revision,
  write,
  planner,
  busy,
  choose,
  close,
  mode,
  switchTo,
}: Projection & {
  readonly mode: Mode
  readonly switchTo: (mode: Mode) => void
}) {
  const fields = dateFields(table, columns)
  const [start, setStart] = useState<string>(fields[0]?.id ?? '')
  const [end, setEnd] = useState<string>(fields[1]?.id ?? '')
  const [range, setRange] = useState(() => initialRange(table, start))
  const [draft, setDraft] = useState<Selected>()
  const [drag, setDrag] = useState<Selected>()
  const [timezone, setZone] = useState('UTC')
  const [utc, setUtc] = useState('')
  const [destination, setDestination] = useState('')
  const [error, warn] = useState<string>()
  const config = { mode, start, end, ...range, timezone }
  const projection = projectSchedule(table, config)
  const first = day(range.from)
  const locked = busy || drag !== undefined || draft !== undefined
  const rows = new Map<string, Row>(table.rows)
  const target = utc === '' ? destination : zoneDay(timezone, utc)
  function submit(selected: Selected, date: string) {
    setDraft(undefined)
    setDrag(undefined)
    if (write === undefined || busy) return
    if (selected.revision !== revision) {
      warn('Refresh the schedule preview')
      return
    }
    const result = projectSchedule(table, { ...config, move: { record: selected.record, day: date } })
    if (isRefusal(result)) {
      warn(result.message)
      return
    }
    const edits = result.edits ?? []
    warn(edits.length === 0 ? undefined : write(edits, revision, 'Move scheduled item'))
  }
  function drop(event: DragEvent, date: string) {
    if (drag === undefined) return
    event.preventDefault()
    submit(drag, date)
  }
  function rowFor(entry: Item) {
    const row = rows.get(entry.id)
    if (row === undefined) throw Error('Missing scheduled record')
    return row
  }
  function title(entry: Item) {
    const row = rowFor(entry)
    return (
      columns
        .flatMap((field) => {
          if (field === start || field === end) return []
          const index = table.definition.fields.findIndex((f) => f.id === field)
          return row.values[index]?.display ?? []
        })
        .find((label) => label !== '') ?? 'Scheduled item'
    )
  }
  function item(entry: Item) {
    const row = rowFor(entry),
      name = title(entry)
    const movable = write !== undefined && !busy && draft === undefined
    return (
      <article
        key={entry.id}
        aria-label={name}
        draggable={movable}
        style={
          mode === 'calendar'
            ? undefined
            : { gridColumn: String(entry.offset + 1) + ' / span ' + entry.days, gridRow: entry.lane + 2 }
        }
        onDragStart={() => {
          warn(undefined)
          setDrag({ record: entry.id, revision })
        }}
        onDragEnd={() => setDrag(undefined)}
      >
        <strong>{name}</strong>
        <small>
          {entry.start} – {entry.end}
        </small>
        <div className="ao-record-actions">
          <Press says={(write === undefined ? 'View ' : 'Edit ') + name} off={locked} onPress={() => choose(row)} />
          {write === undefined ? null : (
            <Press
              says={'Move ' + name}
              off={locked}
              onPress={() => {
                warn(undefined)
                setDraft({ record: entry.id, revision })
                setDestination(entry.start)
                setUtc('')
              }}
            />
          )}
        </div>
      </article>
    )
  }
  function pick(date: string) {
    if (draft !== undefined) {
      setDestination(date)
      setUtc('')
    } else setRange({ from: date, through: format((day(date) ?? 0) + 13) ?? '9999-12-31' })
  }
  const preview =
    draft === undefined || isRefusal(target)
      ? undefined
      : projectSchedule(table, { ...config, move: { record: draft.record, day: target } })
  const changes = preview === undefined || isRefusal(preview) ? undefined : preview.edits
  const dates =
    first === undefined || isRefusal(projection)
      ? []
      : Array.from({ length: projection.days }, (_, i) => format(first + i) ?? '')
  const starts = new Map<number, Item[]>()
  if (!isRefusal(projection))
    for (const entry of projection.entries) {
      const items = starts.get(entry.offset) ?? []
      items.push(entry)
      starts.set(entry.offset, items)
    }
  return (
    <section className="ao-record-view ao-record-schedule" aria-label={'Record ' + mode}>
      <div className="ao-grid-tools">
        <Press says="Grid" off={busy} onPress={close} />
        <Press
          says={mode === 'calendar' ? 'Timeline' : 'Calendar'}
          off={locked}
          onPress={() => switchTo(mode === 'calendar' ? 'timeline' : 'calendar')}
        />
        {mode === 'gantt' ? (
          <Press says="Timeline" off={locked} onPress={() => switchTo('timeline')} />
        ) : (
          <Press
            says="Gantt"
            off={locked}
            onPress={() => {
              warn(undefined)
              switchTo('gantt')
            }}
          />
        )}
        <label>
          Start{' '}
          <select
            className="ao-input"
            aria-label="Start field"
            value={start}
            disabled={locked}
            onChange={(e) => setStart(e.currentTarget.value)}
          >
            {fields.map((f) => (
              <option value={f.id} key={f.id}>
                {f.label}
              </option>
            ))}
          </select>
        </label>
        <label>
          End{' '}
          <select
            className="ao-input"
            aria-label="End field"
            value={end}
            disabled={locked}
            onChange={(e) => setEnd(e.currentTarget.value)}
          >
            {fields.map((f) => (
              <option value={f.id} key={f.id}>
                {f.label}
              </option>
            ))}
          </select>
        </label>
        <label>
          From{' '}
          <input
            type="date"
            className="ao-input"
            value={range.from}
            disabled={locked}
            onChange={(e) => setRange({ ...range, from: e.currentTarget.value })}
          />
        </label>
        <label>
          Through{' '}
          <input
            type="date"
            className="ao-input"
            value={range.through}
            disabled={locked}
            onChange={(e) => setRange({ ...range, through: e.currentTarget.value })}
          />
        </label>
      </div>
      {error === undefined ? null : <p role="alert">{error}</p>}
      {draft === undefined ? null : (
        <div className="ao-grid-tools">
          <label>
            Start day{' '}
            <input
              type="date"
              className="ao-input"
              value={destination}
              onChange={(e) => {
                setUtc('')
                setDestination(e.currentTarget.value)
              }}
            />
          </label>
          <label>
            Time zone <input className="ao-input" value={timezone} onChange={(e) => setZone(e.currentTarget.value)} />
          </label>
          <label>
            UTC instant{' '}
            <input
              type="datetime-local"
              className="ao-input"
              value={utc}
              onChange={(e) => setUtc(e.currentTarget.value)}
            />
          </label>
          <span>
            {changes === undefined
              ? 'Choose a valid date and time zone'
              : changes.length === 0
                ? 'Dates unchanged'
                : 'New dates ' + String(changes[0]?.display) + ' – ' + String(changes[1]?.display)}
          </span>
          <Press
            says="Move item"
            look="main"
            off={busy || changes === undefined || changes.length === 0}
            onPress={() => {
              if (!isRefusal(target)) submit(draft, target)
            }}
          />
          <Press says="Cancel" onPress={() => setDraft(undefined)} />
        </div>
      )}
      {isRefusal(projection) ? (
        <p role="alert">{projection.message}</p>
      ) : mode === 'gantt' ? (
        <GanttTasks
          key={JSON.stringify([start, end, range])}
          table={table}
          config={config}
          dates={dates}
          entries={projection.entries}
          revision={revision}
          write={write}
          planner={planner}
          busy={busy}
          title={title}
          pick={pick}
          open={(entry) => choose(rowFor(entry))}
        />
      ) : (
        <>
          <small>
            {projection.total} scheduled · {projection.lanes} lanes
            {write === undefined ? '' : ' · Drag to a day or choose Move for a UTC instant'}
          </small>
          {mode === 'timeline' ? (
            <DateAxis
              dates={dates}
              dragging={drag !== undefined}
              entries={projection.entries}
              drop={drop}
              pick={pick}
              render={item}
            />
          ) : (
            <div
              className={'ao-date-window ao-date-' + mode}
              style={{
                gridTemplateColumns: 'repeat(7, minmax(150px, 1fr))',
              }}
            >
              {dates.map((date, index) => (
                <section
                  key={date}
                  onDragOver={(e) => {
                    if (drag !== undefined) e.preventDefault()
                  }}
                  onDrop={(e) => drop(e, date)}
                >
                  <button type="button" aria-label={'Day ' + date} onClick={() => pick(date)}>
                    {date}
                  </button>
                  {starts.get(index)?.map(item)}
                </section>
              ))}
            </div>
          )}
        </>
      )}
    </section>
  )
}
