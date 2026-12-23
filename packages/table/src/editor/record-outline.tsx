import { useState } from 'react'
import { Press } from '@office/draw/editor'
import { outline } from '../model/outline.ts'
import type { Row } from '../model/records.ts'
import type { Projection } from './record-projection.ts'
import { useRowWindow } from './row-window.ts'

interface Selected {
  readonly row: Row
  readonly revision: number
}
const rowHeight = 52
export function RecordOutline({ table, planner, busy, choose, columns, close, revision }: Projection) {
  const [draft, select] = useState<Selected>()
  const [parent, setParent] = useState('')
  const [position, setPosition] = useState('1')
  const [error, warn] = useState<string>()
  const { area, measure, update } = useRowWindow(rowHeight)
  const move = planner('moveRecord'),
    fold = planner('collapseRecord')
  const rows = outline(table)
  const start = Math.min(area.first, Math.max(0, rows.length - area.count))
  const visible = rows.slice(start, start + area.count)
  const locked = busy || draft !== undefined
  const title = (row: Row) => {
    const first = row.values.find((v) => v.field === columns[0])?.display ?? ''
    return first.trim() === '' ? row.id : first
  }
  const change = (row: Row, collapsed: boolean) => {
    if (fold !== undefined)
      warn(
        fold(
          [{ edit: 'collapseRecord', table: table.definition.id, record: row.id, collapsed }],
          revision,
          collapsed ? 'Collapse branch' : 'Expand branch',
        ),
      )
  }
  function submit() {
    if (move === undefined || draft === undefined) return
    if (draft.revision !== revision) {
      select(undefined)
      warn('Refresh the branch before moving it')
      return
    }
    const step = {
      edit: 'moveRecord',
      table: table.definition.id,
      record: draft.row.id,
      parent: parent === '' ? null : parent,
      position: Number(position) - 1,
    }
    const problem = move([step], revision, 'Move branch')
    warn(problem)
    if (problem === undefined) select(undefined)
  }
  return (
    <section className="ao-record-view" aria-label="Outline list">
      <div className="ao-grid-tools">
        <Press says="Grid" off={locked} onPress={close} />
        <strong>{table.definition.label}</strong>
        <small>
          {rows.length} visible of {table.rows.size}
        </small>
      </div>
      {draft === undefined ? null : (
        <div className="ao-grid-tools">
          <strong>Move {title(draft.row)}</strong>
          <label>
            New parent{' '}
            <select
              className="ao-input"
              aria-label="New parent"
              value={parent}
              onChange={(e) => {
                setParent(e.currentTarget.value)
                setPosition('1')
              }}
            >
              <option value="">Top level</option>
              {rows.map(({ id }) => {
                const candidate = table.rows.get(id)
                return candidate === undefined || candidate.id === draft.row.id ? null : (
                  <option key={id} value={id}>
                    {title(candidate)}
                  </option>
                )
              })}
            </select>
          </label>
          <label>
            Sibling position{' '}
            <input
              type="number"
              min={1}
              className="ao-input"
              value={position}
              onChange={(e) => setPosition(e.currentTarget.value)}
            />
          </label>
          <Press says="Move branch" look="main" off={busy || position === ''} onPress={submit} />
          <Press
            says="Cancel move"
            onPress={() => {
              select(undefined)
              warn(undefined)
            }}
          />
        </div>
      )}
      {error === undefined ? null : <p role="alert">{error}</p>}
      <div className="ao-record-outline" ref={measure} onScroll={(e) => update(e.currentTarget)}>
        <ol
          aria-label="Visible branches"
          style={{
            paddingBlockStart: start * rowHeight,
            paddingBlockEnd: (rows.length - start - visible.length) * rowHeight,
          }}
        >
          {visible.map(({ id, depth, parent, position, collapsed, children }, index) => {
            const row = table.rows.get(id)
            if (row === undefined) throw Error('Missing visible record')
            const name = title(row)
            return (
              <li
                key={id}
                aria-posinset={start + index + 1}
                aria-setsize={rows.length}
                style={{ height: rowHeight, paddingInlineStart: 12 + Math.min(depth, 24) * 22 }}
              >
                {children === 0 ? (
                  <span className="ao-outline-spacer" />
                ) : fold === undefined ? (
                  <span className="ao-outline-spacer">{collapsed ? '▸' : '▾'}</span>
                ) : (
                  <button
                    type="button"
                    aria-label={(collapsed ? 'Expand ' : 'Collapse ') + name}
                    aria-expanded={!collapsed}
                    disabled={locked}
                    onClick={() => change(row, !collapsed)}
                  >
                    {collapsed ? '▸' : '▾'}
                  </button>
                )}
                <button
                  type="button"
                  className="ao-outline-label"
                  aria-label={'Open row ' + name}
                  disabled={locked}
                  onClick={() => choose(row)}
                >
                  {name}
                </button>
                <small>
                  Level {depth + 1}
                  {children === 0 ? '' : ' · ' + children + (children === 1 ? ' child' : ' children')}
                </small>
                {move === undefined ? null : (
                  <button
                    type="button"
                    disabled={locked}
                    aria-label={'Move ' + name}
                    onClick={() => {
                      warn(undefined)
                      select({ row, revision })
                      setParent(parent ?? '')
                      setPosition(String(position + 1))
                    }}
                  >
                    Move
                  </button>
                )}
              </li>
            )
          })}
        </ol>
      </div>
    </section>
  )
}
