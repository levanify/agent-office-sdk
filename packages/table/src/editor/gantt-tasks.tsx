import { TaskPlan } from './task-plan.tsx'
import { Fragment, useState } from 'react'
import { isRefusal, type RecordSchedule, type ScheduleWindow } from '@office/core'
import { Press } from '@office/draw/editor'
import { interval } from '../model/intervals.ts'
import { projectSchedule } from '../read/project-schedule.ts'
import type { ProjectionEditor } from './record-projection.ts'
import type { TableReader } from '../model/records.ts'
import { DateAxis } from './date-axis.tsx'
type Item = RecordSchedule['entries'][number]
interface Draft {
  readonly record: string
  readonly start: string
  readonly end: string
  readonly revision: number
}
const signed = (value: number) => (value > 0 ? '+' : '') + String(value)
type Edge = 'start' | 'end'
export function GanttTasks({
  table,
  config,
  dates,
  entries,
  revision,
  write,
  planner,
  busy,
  title,
  open,
  pick,
}: ProjectionEditor & {
  readonly table: TableReader
  readonly config: ScheduleWindow
  readonly dates: readonly string[]
  readonly entries: readonly Item[]
  readonly busy: boolean
  readonly title: (entry: Item) => string
  readonly pick: (date: string) => void
  readonly open: (entry: Item) => void
}) {
  const [draft, setDraft] = useState<Draft>()
  const [drag, setDrag] = useState<{ readonly task: Draft; readonly edge: Edge }>()
  const [error, warn] = useState<string>()
  const [scale, zoom] = useState<'day' | 'week' | 'month'>('day')
  const movable = write !== undefined && !busy && draft === undefined
  function apply(task: Draft) {
    setDraft(undefined)
    setDrag(undefined)
    if (write === undefined || busy) return
    if (task.revision !== revision) {
      warn('Refresh the schedule preview')
      return
    }
    const { record, start, end } = task
    const result = projectSchedule(table, { ...config, scale, resize: { record, start, end } })
    if (isRefusal(result)) {
      warn(result.message)
      return
    }
    const edits = result.edits ?? []
    warn(edits.length === 0 ? undefined : write(edits, revision, 'Resize task'))
  }
  function render(entry: Item) {
    const label = title(entry)
    const task = { revision, record: entry.id, start: entry.start, end: entry.end }
    const edit = () => {
      warn(undefined)
      setDraft(task)
    }
    function edge(which: Edge) {
      const says = which === 'start' ? 'Start ' : 'Finish '
      return write === undefined ? null : (
        <button
          type="button"
          draggable={movable}
          disabled={!movable}
          aria-label={says + label}
          title={'Drag ' + which + ' to a date'}
          onClick={edit}
          onDragStart={() => {
            warn(undefined)
            setDrag({ task, edge: which })
          }}
          onDragEnd={() => setDrag(undefined)}
        />
      )
    }
    const gridRow = entry.lane + 2
    return (
      <Fragment key={entry.id}>
        <div className="ao-task-label" style={{ gridRow }}>
          <div>
            <button type="button" disabled={busy || draft !== undefined} onClick={() => open(entry)}>
              {label}
            </button>
            {entry.baseline === undefined ? null : (
              <small>
                {label} · {entry.baseline.start} – {entry.baseline.end} · {signed(entry.baseline.startDays)} /{' '}
                {signed(entry.baseline.endDays)} days
              </small>
            )}
          </div>
          {write === undefined ? null : <Press says={'Resize ' + label} off={!movable} onPress={edit} />}
        </div>
        <article aria-label={label} style={{ gridRow, gridColumn: String(entry.offset + 2) + ' / span ' + entry.days }}>
          {edge('start')}
          <small title={entry.start + ' – ' + entry.end}>
            {entry.start} – {entry.end}
          </small>
          {edge('end')}
        </article>
      </Fragment>
    )
  }
  return (
    <>
      <div className="ao-grid-tools">
        <label>
          Time scale{' '}
          <select
            className="ao-input"
            aria-label="Time scale"
            value={scale}
            onChange={(e) => {
              const value = e.currentTarget.value
              zoom(value === 'week' || value === 'month' ? value : 'day')
            }}
          >
            <option value="day">Day</option>
            <option value="week">Week</option>
            <option value="month">Month</option>
          </select>
        </label>
        {draft === undefined ? (
          write === undefined ? null : (
            <small>Drag a bar edge to a day or choose Resize.</small>
          )
        ) : (
          <>
            <label>
              Task start{' '}
              <input
                type="date"
                value={draft.start}
                className="ao-input"
                onChange={(e) => setDraft({ ...draft, start: e.currentTarget.value })}
              />
            </label>
            <label>
              Task end{' '}
              <input
                type="date"
                value={draft.end}
                className="ao-input"
                onChange={(e) => setDraft({ ...draft, end: e.currentTarget.value })}
              />
            </label>
            <Press
              says="Apply dates"
              look="main"
              off={busy || interval(draft.record, draft.start, draft.end) === undefined}
              onPress={() => apply(draft)}
            />
            <Press says="Cancel" onPress={() => setDraft(undefined)} />
          </>
        )}
      </div>
      {error === undefined ? null : <p role="alert">{error}</p>}
      <TaskPlan
        config={config}
        entries={entries}
        title={title}
        table={table}
        revision={revision}
        write={write}
        planner={planner}
        busy={busy || draft !== undefined}
      />
      <DateAxis
        scale={scale}
        entries={entries}
        dates={dates}
        dragging={drag !== undefined}
        drop={(event, date) => {
          if (drag === undefined) return
          event.preventDefault()
          apply({ ...drag.task, [drag.edge]: date })
        }}
        pick={(date) => {
          if (draft !== undefined) setDraft({ ...draft, end: date })
          else pick(date)
        }}
        render={render}
      />
    </>
  )
}
