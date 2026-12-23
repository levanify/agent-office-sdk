import { useState, type ReactNode } from 'react'
import type { BoardAt, FrameReply, RecordSchedule } from '@office/core'
import { Press } from '@office/draw/editor'
import type { Calls, ReplyOf, InputOf } from '../connection/calls.ts'
import { outcomeOf } from '../connection/library.ts'
import { Failure } from '../connection/failure.ts'
import { useWork } from '../hooks/use-work.ts'
import { useConnection } from '../hooks/use-office.ts'
import { Wrong } from '../controls/loads.tsx'

type Calendar = NonNullable<FrameReply['calendar']>
type Standalone = Extract<Calendar, { readonly kind: 'standalone' }>
type Linked = Extract<Calendar, { readonly kind: 'records' }>
interface Resize {
  readonly kind: 'resize'
  readonly id: string
  readonly start: string
  readonly end: string
}
export type ChangeCalendar = (value: Calendar | Resize | null) => void
interface Item {
  readonly id: string
  readonly start: string
  readonly end: string
  readonly label: string
  readonly lane: number
  readonly offset: number
  readonly days: number
  readonly follows?: string | undefined
}
interface Rows {
  readonly tasks: readonly Item[]
  readonly days: number
  readonly select: ((item: Item) => void) | undefined
}
function Bars({ tasks, days, select }: Rows): ReactNode {
  return (
    <section className="ao-board-schedule" aria-label="Schedule bars">
      {tasks.length === 0 ? <p>No tasks in this range.</p> : null}
      {tasks.map((t) => (
        <div className="ao-board-task" key={t.id}>
          <span>
            <strong>{t.label}</strong> · Lane {t.lane} · {t.start} – {t.end}
            {t.follows !== undefined ? ' · After ' + t.follows : ''}
          </span>
          {select ? <Press says={'Change ' + t.label} onPress={() => select(t)} /> : null}
          <div className="ao-board-track">
            <div
              role="img"
              aria-label={t.label + ', ' + t.days + (t.days === 1 ? ' day' : ' days')}
              style={{ marginLeft: (100 * t.offset) / days + '%', width: (100 * t.days) / days + '%' }}
            />
          </div>
        </div>
      ))}
    </section>
  )
}
function dateField(name: string, value: string, set: (value: string) => void) {
  return (
    <label>
      {name}
      <input
        aria-label={name}
        className="ao-input"
        type="date"
        value={value}
        onChange={(e) => set(e.currentTarget.value)}
      />
    </label>
  )
}
function ResizeTask({
  initialTask,
  resize,
}: {
  readonly initialTask: Item
  readonly resize: (value: Resize) => void
}): ReactNode {
  const [start, first] = useState(initialTask.start),
    [end, last] = useState(initialTask.end)
  return (
    <div className="ao-board-fields">
      <strong>{initialTask.label}</strong>
      {dateField('Task start', start, first)}
      {dateField('Task finish', end, last)}
      <Press
        says="Resize task"
        off={start === '' || end === '' || start > end || (start === initialTask.start && end === initialTask.end)}
        onPress={() => resize({ kind: 'resize', id: initialTask.id, start, end })}
      />
    </div>
  )
}
interface Editing {
  readonly change: ChangeCalendar | undefined
}
interface Local extends Editing {
  readonly calendar: Standalone | undefined
  readonly cancel: () => void
}
function NewTask({ calendar, change, cancel }: Local): ReactNode {
  const [label, name] = useState(''),
    [start, first] = useState(''),
    [end, last] = useState('')
  const [after, choose] = useState(''),
    [lane, place] = useState('0'),
    [lag, delay] = useState('0')
  if (!change) return null
  const tasks = calendar?.tasks ?? []
  const add = () => {
    const ids = new Set(tasks.map((t) => t.id))
    let n = tasks.length + 1
    while (ids.has('r_' + n)) n++
    const id = 'r_' + n
    const links = [...(calendar?.links ?? [])]
    if (after !== '') links.push({ from: after, to: id, lag: Number(lag) })
    change({ kind: 'standalone', tasks: [...tasks, { id, label, start, end, lane: Number(lane) }], links })
  }
  const number = (text: string, value: string, set: (value: string) => void) => (
    <label>
      {text}
      <input className="ao-input" type="number" min="0" value={value} onChange={(e) => set(e.currentTarget.value)} />
    </label>
  )
  const natural = (n: string) => n !== '' && Number.isSafeInteger(Number(n)) && Number(n) >= 0
  return (
    <div className="ao-board-fields">
      <label>
        New task name
        <input className="ao-input" value={label} maxLength={512} onChange={(e) => name(e.currentTarget.value)} />
      </label>
      {dateField('New task start', start, first)}
      {dateField('New task finish', end, last)}
      {number('Task lane', lane, place)}
      {calendar ? (
        <label>
          After task
          <select
            aria-label="After task"
            className="ao-input"
            value={after}
            onChange={(e) => choose(e.currentTarget.value)}
          >
            <option value="">None</option>
            {tasks.map((t) => (
              <option key={t.id} value={t.id}>
                {t.label}
              </option>
            ))}
          </select>
        </label>
      ) : null}
      {after !== '' ? number('Days between tasks', lag, delay) : null}
      <Press
        says="Add task"
        onPress={add}
        off={
          tasks.length >= 500 ||
          !natural(lane) ||
          !natural(lag) ||
          label.trim() === '' ||
          start === '' ||
          end === '' ||
          end < start
        }
      />
      {calendar ? (
        <Press says="Remove schedule" onPress={() => change(null)} />
      ) : (
        <Press says="Cancel" onPress={cancel} />
      )}
    </div>
  )
}
const day = (value: string) => Date.parse(value) / 86400000
export function LocalCalendar(props: Local): ReactNode {
  const { calendar, change } = props
  const [current, select] = useState<Item>()
  if (!calendar) return <NewTask {...props} />
  const start = Math.min(...calendar.tasks.map((t) => day(t.start))),
    end = Math.max(...calendar.tasks.map((t) => day(t.end)))
  const names = new Map(calendar.tasks.map((t) => [t.id, t.label]))
  const follows = new Map<string, string[]>()
  for (const edge of calendar.links) {
    const name = names.get(edge.from)
    if (name !== undefined)
      follows.set(edge.to, [...(follows.get(edge.to) ?? []), name + (edge.lag > 0 ? ' + ' + edge.lag + 'd' : '')])
  }
  const rows = calendar.tasks
    .map((t) => ({
      ...t,
      offset: day(t.start) - start,
      days: day(t.end) - day(t.start) + 1,
      follows: follows.get(t.id)?.join(', '),
    }))
    .sort((a, b) => (a.lane === b.lane ? a.offset - b.offset : a.lane - b.lane))
  return (
    <section className="ao-board-linked" aria-label="Standalone schedule">
      <NewTask {...props} />
      <Bars tasks={rows} days={end - start + 1} select={change ? select : undefined} />
      {current && change ? <ResizeTask key={current.id} initialTask={current} resize={change} /> : null}
    </section>
  )
}
interface Remote extends Editing {
  readonly boardAt: BoardAt
  readonly calls: Calls
  readonly calendar: Linked
}
interface Loaded {
  readonly page: ReplyOf<'fetch'>
  readonly timeline: RecordSchedule
  readonly editable: boolean
}
export function LinkedCalendar({ boardAt, calls, calendar, change }: Remote): ReactNode {
  const { finished, follow } = useConnection(),
    work = useWork()
  const [from, first] = useState(''),
    [through, last] = useState('')
  const [view, show] = useState<Loaded>()
  const [selected, select] = useState<Item>()
  const [recent, remember] = useState<string>()
  const { source, table, start, end } = calendar
  const schedule = { mode: 'gantt', scale: 'day', timezone: 'UTC', from, through, start, end } as const
  const grid = { columns: [start, end], frozen: 0, schedule }
  const request = { id: source, place: table, what: 'object', boardAt, limit: 100, recordGrid: grid } as const
  const clear = () => {
    show(undefined)
    select(undefined)
  }
  const refresh = async (input: InputOf<'fetch'> = request) => {
    clear()
    await finished(boardAt.id)
    const page = await calls.act('fetch', input)
    if (!page.recordSchedule) throw new Failure('unsupported', 'Choose a table with schedule support.')
    const editable =
      change !== undefined &&
      (await calls.act('fetch', { id: source, what: 'capabilities', place: 'records.setField' })).operations?.[0]
        ?.permission === 'allowed'
    show({ page, timeline: page.recordSchedule, editable })
  }
  const load = () => work.run(() => refresh())
  const resize = (task: Resize) => {
    if (!view?.editable) return
    const revision = view.page.revision
    const update = { ...schedule, resize: { record: task.id, start: task.start, end: task.end } }
    work.run(async () => {
      clear()
      await finished(boardAt.id)
      const plan = await calls.act('fetch', { ...request, recordGrid: { ...grid, schedule: update } })
      if (plan.revision !== revision) throw new Failure('changed_since', 'Show the current schedule before resizing.')
      const edits = plan.recordSchedule?.edits
      if (!edits) throw new Failure('unsupported', 'This table cannot change task dates.')
      if (edits.length === 0) return refresh()
      const done = await calls.act('edit', {
        id: source,
        boardAt: { ...boardAt, schedule: update },
        baseRevision: revision,
        exactRevision: true,
        request: plan.request,
        seen: [plan.seen],
        edits: [...edits],
      })
      remember(done.change)
      if (done.approvalUrl !== undefined) follow(outcomeOf(done.approvalUrl), load)
      else await refresh()
    })
  }
  const undo = () =>
    work.run(async () => {
      if (recent === undefined) return
      clear()
      const done = await calls.act('undo', { of: [recent] })
      remember(undefined)
      if (done.approvalUrl !== undefined) follow(outcomeOf(done.approvalUrl), load)
      else await refresh()
    })
  const tasks = view?.timeline.entries.map((t) => ({ ...t, label: t.id })) ?? []
  const current = selected ?? tasks[0]
  return (
    <section className="ao-board-linked" aria-label="Linked schedule">
      <div className="ao-board-fields">
        {dateField('Window start', from, (s) => {
          first(s)
          clear()
        })}
        {dateField('Window end', through, (s) => {
          last(s)
          clear()
        })}
        <Press says="Show schedule" onPress={load} off={work.busy || from === '' || through === '' || through < from} />
        {view?.page.next !== undefined ? (
          <Press
            says="Next tasks"
            onPress={() => work.run(() => refresh({ ...request, after: view.page.next }))}
            off={work.busy}
          />
        ) : null}
        {recent !== undefined && change ? <Press says="Undo date change" onPress={undo} off={work.busy} /> : null}
        {change ? <Press says="Detach schedule" onPress={() => change(null)} off={work.busy} /> : null}
        {view ? <Press says="Hide schedule" onPress={clear} /> : null}
      </div>
      {work.failure ? <Wrong failure={work.failure} /> : null}
      {view ? <Bars tasks={tasks} days={view.timeline.days} select={view.editable ? select : undefined} /> : null}
      {view?.editable && current ? <ResizeTask initialTask={current} key={current.id} resize={resize} /> : null}
    </section>
  )
}
