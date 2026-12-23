import { useState, type ReactNode, type DragEvent } from 'react'
import type { BoardAt, CardMove, FrameReply, RecordBoard } from '@office/core'
import { Press } from '@office/draw/editor'
import type { Calls, ReplyOf, InputOf } from '../connection/calls.ts'
import { outcomeOf } from '../connection/library.ts'
import { Failure } from '../connection/failure.ts'
import { useWork } from '../hooks/use-work.ts'
import { useConnection } from '../hooks/use-office.ts'
import { Wrong } from '../controls/loads.tsx'

type Binding = NonNullable<FrameReply['binding']>
interface Props {
  readonly boardAt: BoardAt
  readonly binding: Binding
  readonly bind: ((value: Binding | null) => void) | undefined
  readonly calls: Calls
}
interface View {
  readonly page: ReplyOf<'fetch'>
  readonly request: InputOf<'fetch'>
  readonly editable: boolean
  readonly offset: number
}
type Scalar = string | number | boolean | null
function normalized(raw: string, mode: string): Scalar {
  if (mode === 'unset') return null
  if (mode === 'number') return Number(raw)
  if (mode === 'boolean') return raw === 'true'
  return raw
}
export function BoardCards({ boardAt, binding, bind, calls }: Props): ReactNode {
  const { finished, follow } = useConnection(),
    work = useWork()
  const [view, show] = useState<View>()
  const [query, filter] = useState(''),
    [field, column] = useState(String(binding.fields[0] ?? '')),
    [mode, kind] = useState('text')
  const [last, remember] = useState<string>()
  const { source, table, group, order, fields, measure } = binding
  const grid = { columns: [...fields], frozen: 0 }
  const read = { id: source, place: table, what: 'object', boardAt, limit: 100 } as const
  const kanban = { group, rank: order }
  const cards = { ...read, recordGrid: { ...grid, kanban } }
  const refresh = async (request: InputOf<'fetch'> = cards, offset = 0) => {
    show(undefined)
    await finished(boardAt.id)
    const page = await calls.act('fetch', request)
    const editable =
      bind !== undefined &&
      !!page.recordBoard &&
      (await calls.act('fetch', { id: source, what: 'capabilities', place: 'records.setField' })).operations?.[0]
        ?.permission === 'allowed'
    show({ page, request, editable, offset })
  }
  const load = () => work.run(() => refresh())
  const grouped = () =>
    work.run(() =>
      refresh({
        ...read,
        recordGrid: grid,
        recordGroup: { dimensions: [group], ...(measure === null ? {} : { duration: measure }) },
        ...(query === '' && mode === 'text'
          ? {}
          : { recordFilter: { mode: 'all', clauses: [{ field, equals: normalized(query, mode) }] } }),
      }),
    )
  const move = (request: CardMove) => {
    if (!view?.editable || !view.page.recordBoard) return
    const revision = view.page.revision
    work.run(async () => {
      show(undefined)
      await finished(boardAt.id)
      const plan = await calls.act('fetch', { ...read, recordGrid: { ...grid, kanban: { ...kanban, move: request } } })
      if (plan.revision !== revision)
        throw new Failure('changed_since', 'The cards changed. Show cards again before moving one.')
      const edits = plan.recordBoard?.edits
      if (!edits) throw new Failure('unsupported', 'Choose a records table with card moves enabled.')
      if (edits.length === 0) return refresh()
      const reply = await calls.act('edit', {
        id: source,
        boardAt: { ...boardAt, move: request },
        baseRevision: revision,
        exactRevision: true,
        request: plan.request,
        seen: [plan.seen],
        edits: [...edits],
      })
      remember(reply.change)
      if (reply.approvalUrl !== undefined) follow(outcomeOf(reply.approvalUrl), load)
      else await refresh()
    })
  }
  const rollback = () =>
    work.run(async () => {
      if (last === undefined) return
      show(undefined)
      const result = await calls.act('undo', { of: [last] })
      remember(undefined)
      if (result.approvalUrl !== undefined) follow(outcomeOf(result.approvalUrl), load)
      else await refresh()
    })
  const page = view?.page
  return (
    <section className="ao-board-linked" aria-label="Linked records">
      <div className="ao-board-fields">
        <Press says="Show cards" onPress={load} off={work.busy} />
        <label>
          Filter field
          <select
            aria-label="Filter field"
            className="ao-input"
            value={field}
            onChange={(e) => column(e.currentTarget.value)}
          >
            {fields.map((f, i) => (
              <option key={f} value={f}>
                {i + 1} · {f}
              </option>
            ))}
          </select>
        </label>
        <label>
          Compare as
          <select
            className="ao-input"
            aria-label="Filter type"
            value={mode}
            onChange={(e) => {
              kind(e.currentTarget.value)
              filter('')
            }}
          >
            <option value="text">Text or ID</option>
            <option value="number">Number</option>
            <option value="boolean">True or false</option>
            <option value="unset">Unset</option>
          </select>
        </label>
        {mode === 'unset' ? null : mode === 'boolean' ? (
          <select
            className="ao-input"
            aria-label="Filter value"
            value={query}
            onChange={(e) => filter(e.currentTarget.value)}
          >
            <option value="">False</option>
            <option value="true">True</option>
          </select>
        ) : (
          <label>
            Filter value
            <input
              className="ao-input"
              value={query}
              type={mode === 'number' ? 'number' : 'text'}
              onChange={(e) => filter(e.currentTarget.value)}
            />
          </label>
        )}
        <Press says="Group records" onPress={grouped} off={work.busy || (mode === 'number' && query === '')} />
        {last !== undefined && bind ? <Press says="Undo card move" onPress={rollback} off={work.busy} /> : null}
        {bind ? <Press says="Detach table" onPress={() => bind(null)} off={work.busy} /> : null}
        {view ? <Press says="Hide records" onPress={() => show(undefined)} /> : null}
      </div>
      {work.failure ? <Wrong failure={work.failure} /> : null}
      {view && page ? (
        page.recordBoard ? (
          <Lanes board={page.recordBoard} view={view} move={move} />
        ) : (
          <section aria-label="Grouped records">
            {page.objects?.map((item) => (
              <p key={item.id}>
                {item.record?.groups?.map((g) => (
                  <strong key={g.field}>
                    {String(g.key ?? 'Unassigned')} · {g.count} {g.elapsed ?? ''}{' '}
                  </strong>
                ))}
                {item.text}
              </p>
            ))}
            {page.objects?.length === 0 ? <p>No matching records</p> : null}
          </section>
        )
      ) : null}
      {view && page?.next !== undefined ? (
        <Press
          says="Next records"
          onPress={() =>
            work.run(() => refresh({ ...view.request, after: page.next }, view.offset + (page.objects?.length ?? 0)))
          }
        />
      ) : null}
    </section>
  )
}
type Lane = RecordBoard['lanes'][number]
function Lanes({
  view,
  board,
  move,
}: {
  readonly view: View
  readonly board: RecordBoard
  readonly move: (request: CardMove) => void
}): ReactNode {
  const [drag, start] = useState<string>(),
    [draft, select] = useState<CardMove>()
  const movable = view.editable
  const labels = new Map(view.page.objects?.map((item) => [item.id, item.text]))
  const title = (lane: Lane) => (lane.id === null ? 'Unassigned' : lane.label)
  function drop(event: DragEvent, lane: Lane, before?: string) {
    event.preventDefault()
    event.stopPropagation()
    if (drag === undefined || drag === before) return
    const keys = lane.ids.filter((id) => id !== drag)
    const position = before === undefined ? lane.count - Number(lane.ids.includes(drag)) : keys.indexOf(before)
    move({ record: drag, destination: lane.id, position })
    start(undefined)
  }
  return (
    <>
      {draft ? (
        <div className="ao-board-fields">
          <label>
            Move to lane
            <select
              className="ao-input"
              aria-label="Move to lane"
              value={draft.destination ?? ''}
              onChange={(e) =>
                select({
                  ...draft,
                  destination: e.currentTarget.value === '' ? null : e.currentTarget.value,
                  position: 0,
                })
              }
            >
              {board.lanes.map((lane) => (
                <option key={lane.id ?? ''} value={lane.id ?? ''}>
                  {title(lane)}
                </option>
              ))}
            </select>
          </label>
          <label>
            Lane position
            <input
              className="ao-input"
              type="number"
              min={0}
              value={draft.position}
              onChange={(e) => select({ ...draft, position: Number(e.currentTarget.value) })}
            />
          </label>
          <Press says="Move card" onPress={() => move(draft)} />
          <Press says="Cancel move" onPress={() => select(undefined)} />
        </div>
      ) : null}
      <div className="ao-board-card-lanes">
        {board.lanes.map((lane) => (
          <section
            key={lane.id ?? ''}
            aria-label={title(lane)}
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => drop(e, lane)}
          >
            <strong>
              {title(lane)} · {lane.count}
            </strong>
            {lane.ids.map((id) => {
              const label = labels.get(id) ?? id
              const draggable = movable && !draft && view.offset === 0 && view.page.next === undefined
              return (
                <article
                  key={id}
                  aria-label={label}
                  draggable={draggable}
                  onDragStart={() => start(id)}
                  onDragEnd={() => start(undefined)}
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => drop(e, lane, id)}
                >
                  <span>{label}</span>
                  {movable ? (
                    <button
                      type="button"
                      className="ao-press"
                      aria-label={'Move ' + label}
                      onClick={() => select({ record: id, destination: lane.id, position: 0 })}
                    >
                      Move
                    </button>
                  ) : null}
                </article>
              )
            })}
          </section>
        ))}
      </div>
    </>
  )
}
