import type { ProjectionEditor } from './record-projection.ts'
import { dateFields, ScheduleView } from './record-schedule.tsx'
import { useState, type CSSProperties, type ReactNode } from 'react'
import { isRefusal, type RecordGrid } from '@office/core'
import { scrolledTo, watchSize } from '@office/draw/editor'
import { boardFields, RecordBoardView } from './record-board.tsx'
import { RecordDashboardView } from './record-dashboard.tsx'
import { Subtotals } from './group-records.tsx'
import { elapsed, privateRows } from '../read/private-rows.ts'
import { type Row, type TableReader } from '../model/records.ts'
import { type Choice } from './choice-labels.tsx'
import { details } from './scalar-input.tsx'
import { Columns, usePrivateColumns } from './private-columns.tsx'
const controls = 96,
  height = 60,
  width = 184,
  extra = 8
function frozenStyle(index: number, frozen: number): CSSProperties | undefined {
  if (index === -1) return { position: 'sticky', left: 0 }
  return index >= frozen ? undefined : { position: 'sticky', left: controls + index * width }
}
function Spacer({ size, columns }: { readonly size: number; readonly columns: number }) {
  return size <= 0 ? null : (
    <tr aria-hidden="true" className="ao-grid-gap">
      <td colSpan={columns + 1} style={{ height: size * height }} />
    </tr>
  )
}
interface GridProps {
  readonly table: TableReader
  readonly rename: ((field: Choice) => void) | undefined
  readonly editable: boolean
  readonly busy: boolean
  readonly active: string | undefined
  readonly choose: (row: Row) => void
}
export function Grid({
  scope,
  detailsFor,
  ...props
}: GridProps &
  ProjectionEditor & {
    readonly scope: string | undefined
    readonly detailsFor: (layout: RecordGrid) => ReactNode
  }) {
  const settings = usePrivateColumns(scope, props.table.definition.fields)
  const [mode, open] = useState<'kanban' | 'calendar' | 'timeline'>()
  const { columns, group, filter, rules, order } = settings.layout
  const { groups, ranks } = boardFields(props.table, columns)
  const full = group === undefined && filter === undefined && rules === undefined && order.length === 0
  const eligible = full && groups.length > 0 && ranks.length > 0
  const dates = full && dateFields(props.table, columns).length >= 2
  return (
    <>
      {mode === 'kanban' && eligible ? (
        <RecordBoardView {...props} columns={columns} close={() => open(undefined)} />
      ) : mode !== undefined && mode !== 'kanban' && dates ? (
        <ScheduleView {...props} columns={columns} close={() => open(undefined)} mode={mode} switchTo={open} />
      ) : (
        <Rows
          {...props}
          settings={settings}
          board={eligible ? () => open('kanban') : undefined}
          schedule={dates ? open : undefined}
        />
      )}
      {detailsFor(settings.layout)}
    </>
  )
}

function Rows({
  settings,
  board,
  schedule,
  table,
  editable,
  busy,
  active,
  choose,
  rename,
}: GridProps & {
  readonly schedule: ((mode: 'calendar' | 'timeline') => void) | undefined
  readonly board: (() => void) | undefined
  readonly settings: ReturnType<typeof usePrivateColumns>
}) {
  const { label, fields: all } = table.definition
  const {
    layout: { columns, frozen, order, group, unit = 'hours' },
    sort,
  } = settings
  const fields = columns.flatMap((id) => all.find((field) => field.id === id) ?? [])
  const [area, set] = useState({ first: 0, count: 40 })
  const update = (box: HTMLDivElement) => {
    const { y, height: size } = scrolledTo(box)
    const first = Math.max(0, Math.floor(y / height) - extra),
      count = Math.ceil(size / height) + 2 * extra + 1
    set((prev) => (prev.first === first && prev.count === count ? prev : { first, count }))
  }
  const [measure] = useState(() => (box: HTMLDivElement | null) => {
    if (box === null) return
    const change = () => update(box)
    change()
    return watchSize(box, change)
  })
  const grouping = group?.duration === undefined ? group : { ...group, unit }
  const sorted = privateRows(table, order, settings.layout.filter, grouping, columns, settings.layout.rules)
  const dimensions = grouping?.dimensions ?? []
  const length = dimensions.length + fields.length
  const tools = <Columns schedule={schedule} board={board} table={table} settings={settings} busy={busy} />
  if (isRefusal(sorted))
    return (
      <section className="ao-record-view" aria-label="Table view">
        {tools}
        <p role="alert">{sorted.message}</p>
      </section>
    )
  const rows = new Map<string, Row>(table.rows)
  const start = Math.min(area.first, Math.max(0, sorted.length - area.count)),
    stop = start + area.count
  return (
    <section className="ao-record-view" aria-label="Table view">
      {tools}
      {grouping === undefined || settings.layout.dashboard === undefined ? null : (
        <RecordDashboardView
          key={String(settings.active) + '/' + String(sorted.length)}
          layout={settings.layout.dashboard}
          group={grouping}
          rows={sorted}
        />
      )}
      <div
        className="ao-record-grid"
        role="region"
        aria-label="Grid rows"
        ref={measure}
        style={{ scrollPaddingInlineStart: controls + width * frozen }}
        onScroll={(event) => update(event.currentTarget)}
      >
        <table aria-label={label} aria-rowcount={sorted.length + 1} style={{ width: controls + length * width }}>
          <colgroup>
            <col style={{ width: controls }} />
            {fields.map((field) => (
              <col key={field.id} style={{ width }} />
            ))}
            {dimensions.map((id) => (
              <col key={'group-' + id} style={{ width }} />
            ))}
          </colgroup>
          <thead>
            <tr>
              <th scope="col" style={frozenStyle(-1, frozen)}>
                Contact
              </th>
              {fields.map((field, index) => (
                <th
                  key={field.id}
                  scope="col"
                  style={frozenStyle(index, frozen)}
                  aria-sort={
                    order[0]?.field !== field.id ? undefined : order[0].direction === 'asc' ? 'ascending' : 'descending'
                  }
                >
                  <button type="button" title={'Sort ' + field.label} onClick={() => sort(field.id)}>
                    {field.label}
                    {order.map(({ field: id, direction }, index) =>
                      id === field.id ? (
                        <span key={id}>
                          {direction === 'asc' ? ' ↑' : ' ↓'}
                          {index + 1}
                        </span>
                      ) : null,
                    )}
                  </button>
                  {field.kind === 'choice' && rename !== undefined ? (
                    <button
                      type="button"
                      disabled={busy}
                      aria-label={'Rename ' + field.label + ' options'}
                      onClick={() => rename(field)}
                    >
                      Labels
                    </button>
                  ) : null}
                  <small aria-hidden="true">
                    {details(field)}
                    {field.required ? ' · required' : ''}
                  </small>
                </th>
              ))}
              {dimensions.map((id) => (
                <th key={'group-' + id} scope="col">
                  {fields.find((field) => field.id === id)?.label} subtotal
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            <Spacer size={start} columns={length} />
            {sorted.slice(start, stop).map(({ id, cells, groups, highlight }, i) => {
              const byId = new Map<string, (typeof cells)[number]>(cells.map((cell) => [cell.field, cell]))
              const shown = columns.flatMap((id) => byId.get(id) ?? [])

              const row = rows.get(id)
              if (row === undefined) throw Error('Missing sorted row')
              const name =
                shown.find((cell) => cell.display !== null && cell.display !== '')?.display ?? String(i + start + 1)
              const hint =
                highlight === undefined ? undefined : 'Rule ' + String(highlight.priority) + ' · ' + highlight.color
              return (
                <tr
                  key={row.id}
                  aria-rowindex={i + start + 2}
                  style={{
                    height,
                    backgroundColor:
                      highlight === undefined
                        ? undefined
                        : 'color-mix(in srgb, ' + highlight.color + ' 14%, var(--paper))',
                  }}
                  data-selected={active === row.id}
                >
                  <td style={frozenStyle(-1, frozen)}>
                    {highlight === undefined ? null : (
                      <span
                        role="img"
                        aria-label={hint}
                        title={hint}
                        className="ao-rule-mark"
                        style={{ backgroundColor: highlight.color }}
                      />
                    )}
                    <button
                      type="button"
                      disabled={busy}
                      aria-label={(editable ? 'Edit ' : 'View ') + name}
                      onClick={() => choose(row)}
                    >
                      {editable ? 'Edit' : 'View'}
                    </button>
                  </td>
                  {shown.map(({ field, display, value, kind }, index) => (
                    <td key={field} style={frozenStyle(index, frozen)}>
                      <span title={display ?? undefined}>
                        {kind === 'duration' && typeof value === 'number' ? elapsed(value, unit) : (display ?? '—')}
                      </span>
                      {kind === 'duration' || value === display || value === null ? null : (
                        <small>{String(value)}</small>
                      )}
                    </td>
                  ))}
                  {groups === undefined ? null : <Subtotals groups={groups} cells={byId} />}
                </tr>
              )
            })}
            <Spacer size={sorted.length - stop} columns={length} />
          </tbody>
        </table>
        {table.rows.size > 0 && sorted.length === 0 ? (
          <p className="ao-record-empty">No records match these conditions.</p>
        ) : null}
        {table.rows.size === 0 ? <p className="ao-record-empty">No contacts in this table.</p> : null}
      </div>
    </section>
  )
}
