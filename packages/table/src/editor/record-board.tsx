import { useState, type DragEvent } from 'react'
import { isRefusal, type CardEdits } from '@office/core'
import { Press } from '@office/draw/editor'
import type { Row, TableReader } from '../model/records.ts'
import { cardLanes, type Lane } from '../read/kanban.ts'

export interface CardEditor {
  readonly revision: number
  readonly write: ((edits: CardEdits, revision: number) => string | undefined) | undefined
}
interface Card {
  readonly record: string
  readonly revision: number
}
interface Draft extends Card {
  readonly destination: string | null
  readonly position: string
}
const laneName = (lane: Lane) => (lane.id === null ? 'Unassigned' : lane.label)
export function boardFields(table: TableReader, columns: readonly string[]) {
  const fields = table.definition.fields.filter((field) => columns.includes(field.id))
  return {
    groups: fields.filter((field) => field.kind === 'choice' && !field.multiple),
    ranks: fields.filter((field) => field.kind === 'decimal'),
  }
}
export function RecordBoardView({
  table,
  columns,
  revision,
  write,
  busy,
  choose,
  close,
}: CardEditor & {
  readonly table: TableReader
  readonly columns: readonly string[]
  readonly busy: boolean
  readonly choose: (row: Row) => void
  readonly close: () => void
}) {
  const { groups, ranks } = boardFields(table, columns)
  const [group, setGroup] = useState<string>(groups[0]?.id ?? '')
  const [rank, setRank] = useState<string>(ranks[0]?.id ?? '')
  const [drag, setDrag] = useState<Card>()
  const [draft, setDraft] = useState<Draft>()
  const [error, warn] = useState<string>()
  const board = cardLanes(table, group, rank)
  const rows = new Map<string, Row>(table.rows)
  const labels = new Map<string, string>(table.definition.fields.map((field) => [field.id, field.label]))
  function submit(card: Card, destination: string | null, position: number) {
    if (write === undefined || busy || isRefusal(board)) return
    setDraft(undefined)
    setDrag(undefined)
    if (card.revision !== revision) {
      warn('Read the current card order')
      return
    }
    const edits = board.plan({ record: card.record, destination, position })
    warn(isRefusal(edits) ? edits.message : edits.length === 0 ? undefined : write(edits, card.revision))
  }
  function drop(event: DragEvent, lane: Lane, before?: string) {
    event.preventDefault()
    event.stopPropagation()
    if (drag === undefined || drag.record === before) return
    const ids = lane.ids.filter((id) => id !== drag.record)
    submit(drag, lane.id, before === undefined ? ids.length : ids.indexOf(before))
  }
  const locked = busy || drag !== undefined || draft !== undefined
  const movable = write !== undefined && !busy && draft === undefined
  return (
    <section className="ao-record-view" aria-label="Kanban board">
      <div className="ao-grid-tools">
        <Press says="Grid" off={busy} onPress={close} />
        <label>
          Group by{' '}
          <select
            className="ao-input"
            value={group}
            disabled={locked}
            onChange={(event) => setGroup(event.currentTarget.value)}
          >
            {groups.map((field) => (
              <option key={field.id} value={field.id}>
                {field.label}
              </option>
            ))}
          </select>
        </label>
        <label>
          Rank by{' '}
          <select
            className="ao-input"
            value={rank}
            disabled={locked}
            onChange={(event) => setRank(event.currentTarget.value)}
          >
            {ranks.map((field) => (
              <option key={field.id} value={field.id}>
                {field.label}
              </option>
            ))}
          </select>
        </label>
        {write === undefined ? null : <small>Drop before another card or at the end of a lane.</small>}
      </div>
      {error === undefined ? null : <p role="alert">{error}</p>}
      {isRefusal(board) ? (
        <p role="alert">{board.message}</p>
      ) : (
        <>
          {draft === undefined ? null : (
            <div className="ao-grid-tools">
              <label>
                Destination{' '}
                <select
                  className="ao-input"
                  aria-label="Destination"
                  value={draft.destination ?? ''}
                  onChange={(e) =>
                    setDraft({
                      ...draft,
                      destination: e.currentTarget.value === '' ? null : e.currentTarget.value,
                      position: '0',
                    })
                  }
                >
                  {board.lanes.map((lane) => (
                    <option key={lane.id ?? ''} value={lane.id ?? ''}>
                      {laneName(lane)}
                    </option>
                  ))}
                </select>
              </label>
              <label>
                Position{' '}
                <input
                  className="ao-input"
                  type="number"
                  min={0}
                  aria-label="Position"
                  value={draft.position}
                  onChange={(e) => setDraft({ ...draft, position: e.currentTarget.value })}
                />
              </label>
              <small>First position is 0.</small>
              <Press
                says="Move card"
                look="main"
                off={busy || draft.position === ''}
                onPress={() => submit(draft, draft.destination, Number(draft.position))}
              />
              <Press says="Cancel" onPress={() => setDraft(undefined)} />
            </div>
          )}
          <div className="ao-record-lanes">
            {board.lanes.map((lane) => (
              <section
                key={lane.id ?? ''}
                aria-label={laneName(lane)}
                onDragOver={(event) => {
                  if (drag !== undefined) event.preventDefault()
                }}
                onDrop={(event) => drop(event, lane)}
              >
                <h3>
                  {laneName(lane)} <span>{lane.ids.length}</span>
                </h3>
                {lane.ids.map((id, position) => {
                  const row = rows.get(id),
                    data = board.rows.get(id)
                  if (row === undefined || data === undefined) throw Error('Missing Kanban card')
                  const cells = columns.flatMap((field) => data.cells.find((cell) => cell.field === field) ?? [])
                  const title = cells.find(
                    (cell) =>
                      cell.field !== group && cell.field !== rank && cell.display !== null && cell.display !== '',
                  )
                  const name = title?.display ?? 'Card ' + String(position + 1)
                  return (
                    <article
                      key={id}
                      aria-label={name}
                      draggable={movable}
                      onDragStart={() => {
                        warn(undefined)
                        setDrag({ record: id, revision })
                      }}
                      onDragEnd={() => setDrag(undefined)}
                      onDrop={(event) => drop(event, lane, id)}
                    >
                      <strong>{name}</strong>
                      {cells
                        .filter((cell) => cell !== title && cell.field !== group)
                        .map((cell) => (
                          <small key={cell.field}>
                            {labels.get(cell.field)} · {cell.display ?? '—'}
                          </small>
                        ))}
                      <div className="ao-record-actions">
                        <Press
                          says={write === undefined ? 'View ' + name : 'Edit ' + name}
                          off={locked}
                          onPress={() => choose(row)}
                        />
                        {write === undefined ? null : (
                          <Press
                            says={'Move ' + name}
                            off={locked}
                            onPress={() => {
                              warn(undefined)
                              setDraft({ record: id, revision, destination: lane.id, position: String(position) })
                            }}
                          />
                        )}
                      </div>
                    </article>
                  )
                })}
                {movable ? <div className="ao-lane-end">Drop last in {laneName(lane)}</div> : null}
              </section>
            ))}
          </div>
        </>
      )}
    </section>
  )
}
