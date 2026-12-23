import { type ReactNode, type DragEvent } from 'react'
import type { RecordSchedule, ScheduleWindow } from '@office/core'
import { useRowWindow } from './row-window.ts'
type Item = RecordSchedule['entries'][number]
type Scale = NonNullable<ScheduleWindow['scale']>
const height = 68
export function DateAxis({
  dates,
  scale,
  dragging,
  drop,
  pick,
  entries,
  render,
}: {
  readonly dates: readonly string[]
  readonly scale?: Scale
  readonly dragging: boolean
  readonly drop: (e: DragEvent, date: string) => void
  readonly pick: (date: string) => void
  readonly entries: readonly Item[]
  readonly render: (entry: Item) => ReactNode
}) {
  const virtual = scale !== undefined
  const { area, measure, update } = useRowWindow(height)
  const first = virtual ? Math.min(area.first, Math.max(0, entries.length - area.count)) : 0
  const shown = virtual ? entries.slice(first, first + area.count) : entries
  const width = scale === 'day' ? 120 : scale === 'week' ? 64 : 32
  return (
    <div
      className={'ao-date-window ' + (virtual ? 'ao-date-gantt' : 'ao-date-timeline')}
      role="region"
      aria-label={virtual ? 'Gantt tasks' : 'Timeline spans'}
      ref={virtual ? measure : undefined}
      onScroll={virtual ? (e) => update(e.currentTarget) : undefined}
      style={{
        gridTemplateColumns:
          (virtual ? '210px ' : '') +
          'repeat(' +
          String(dates.length) +
          ', ' +
          (virtual ? String(width) + 'px' : 'minmax(150px, 1fr)') +
          ')',
        gridTemplateRows: virtual
          ? '52px' + (entries.length === 0 ? '' : ' repeat(' + String(entries.length) + ', ' + String(height) + 'px)')
          : undefined,
      }}
    >
      {virtual ? <strong className="ao-task-heading">Task · {entries.length}</strong> : null}
      {dates.map((date) => (
        <section
          key={date}
          onDragOver={(event) => {
            if (dragging) event.preventDefault()
          }}
          onDrop={(event) => drop(event, date)}
        >
          <button type="button" title={date} aria-label={'Day ' + date} onClick={() => pick(date)}>
            {scale === 'month' ? date.slice(8) : scale === 'week' ? date.slice(5) : date}
          </button>
        </section>
      ))}
      {shown.map(render)}
    </div>
  )
}
