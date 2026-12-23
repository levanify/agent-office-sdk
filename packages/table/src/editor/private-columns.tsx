import { useState, type ReactNode } from 'react'
import {
  isRefusal,
  recordGrid,
  recordOrder,
  type RecordGroup,
  type RecordRules,
  type DashboardLayout,
  type DurationUnit,
  type RecordGrid,
  type RecordDetail,
  type RecordFilter,
  type RecordOrder,
} from '@office/core'
import { Press, tabPreference, rememberInTab } from '@office/draw/editor'
import { z } from 'zod'
import { GroupRecords, ElapsedUnits } from './group-records.tsx'
import { visibleRule } from '../read/private-rows.ts'
import { DashboardSettings } from './record-dashboard.tsx'
import { RecordColors } from './record-colors.tsx'
import { DetailLayout } from './detail-layout.tsx'
import { FilterRecords } from './filter-records.tsx'
import type { Definition, TableReader } from '../model/records.ts'

interface Layout extends RecordGrid {
  readonly group?: RecordGroup | undefined
  readonly unit?: DurationUnit | undefined
  readonly order: RecordOrder
  readonly filter?: RecordFilter | undefined
}
interface Saved {
  readonly active: number
  readonly views: readonly Layout[]
}
const preference = z.object({
  active: z.int().nonnegative(),
  views: z
    .array(
      z.strictObject({
        columns: recordGrid.shape.columns,
        frozen: recordGrid.shape.frozen,
        detail: recordGrid.shape.detail,
        order: z.array(recordOrder.element).max(64).readonly(),
      }),
    )
    .min(1)
    .max(50),
})
function load(scope: string | undefined, defaults: Layout): Saved {
  const saved = scope === undefined ? undefined : tabPreference(scope, preference)
  if (
    saved !== undefined &&
    !isRefusal(saved) &&
    saved.active < saved.views.length &&
    saved.views.every(
      ({ columns, frozen, order, detail }) =>
        detail?.sections.every((s) => s.fields.every((id) => defaults.columns.includes(id))) !== false &&
        frozen <= columns.length &&
        columns.every((field) => defaults.columns.includes(field)) &&
        new Set(columns).size === columns.length &&
        order.every((key) => columns.includes(key.field)) &&
        new Set(order.map((key) => key.field)).size === order.length,
    )
  )
    return saved
  return { active: 0, views: [defaults] }
}
function rearrange(columns: readonly string[], a: number, b: number) {
  const next = columns.slice()
  const source = next[a],
    target = next[b]
  if (source !== undefined && target !== undefined) {
    next[b] = source
    next[a] = target
  }
  return next
}

export function usePrivateColumns(scope: string | undefined, fields: Definition['fields']) {
  const defaults: Layout = { columns: fields.map((f) => f.id), frozen: 0, order: [] }
  const [preferences, set] = useState(() => load(scope, defaults))
  const [error, warn] = useState<string>()
  const { active, views } = preferences
  const layout = views[active] ?? defaults
  const save = (next: Saved) => {
    set(next)
    const result =
      scope === undefined
        ? true
        : rememberInTab(scope, {
            active: next.active,
            views: next.views.map(({ columns, frozen, order, detail }) => ({ columns, frozen, order, detail })),
          })
    warn(isRefusal(result) ? result.message : undefined)
  }
  const apply = (next: Layout) => save({ active, views: views.map((view, i) => (i === active ? next : view)) })
  const sort = (field: string) => {
    const before = layout.order
    const current = before.find((key) => key.field === field)
    if (current === undefined) {
      if (before.length === 64) return warn('Remove a sort key to add another.')
      apply({ ...layout, order: [...before, { field, direction: 'asc' }] })
    } else
      apply({
        ...layout,
        order:
          current.direction === 'asc'
            ? before.map((key) => (key.field === field ? { field, direction: 'desc' } : key))
            : before.filter((key) => key.field !== field),
      })
  }
  const change = (columns: readonly string[], frozen = layout.frozen) => {
    const rules = layout.rules?.filter(({ when }) => visibleRule(when, columns))
    const group =
      layout.group?.dimensions.every((id) => columns.includes(id)) === true &&
      (layout.group.duration === undefined || columns.includes(layout.group.duration))
        ? layout.group
        : undefined
    apply({
      ...layout,
      rules: rules?.length === 0 ? undefined : rules,
      columns,
      group,
      dashboard: group === undefined ? undefined : layout.dashboard,
      frozen: Math.min(frozen, columns.length),
      order: layout.order.filter((key) => columns.includes(key.field)),
    })
  }
  const add = () => save({ active: views.length, views: [...views, layout] })
  const remove = () => save({ active: Math.max(0, active - 1), views: views.filter((_, i) => i !== active) })
  return {
    layout,
    colors: (rules: RecordRules | undefined) => apply({ ...layout, rules }),
    detail: (detail: RecordDetail | undefined) => apply({ ...layout, detail }),
    dashboard: (dashboard: DashboardLayout | undefined) => apply({ ...layout, dashboard }),
    group: (group: RecordGroup | undefined) =>
      apply({ ...layout, group, dashboard: group === undefined ? undefined : layout.dashboard }),
    unit: (unit: DurationUnit) => apply({ ...layout, unit }),
    filter: (filter: RecordFilter | undefined) => apply({ ...layout, filter }),
    sort,
    change,
    add,
    remove,
    active,
    count: views.length,
    error,
    choose: (active: number) => save({ active, views }),
  }
}

export function Columns({
  outline,
  schedule,
  board,
  table,
  settings,
  busy,
}: {
  readonly schedule: ((mode: 'calendar' | 'timeline' | 'gantt') => void) | undefined
  readonly outline: (() => void) | undefined
  readonly board: (() => void) | undefined
  readonly table: TableReader
  readonly settings: ReturnType<typeof usePrivateColumns>
  readonly busy: boolean
}): ReactNode {
  const fields = table.definition.fields
  const [panel, open] = useState<'columns' | 'filters' | 'groups' | 'detail' | 'colors' | 'dashboard'>()
  const shown = panel === 'columns'
  const show = (columns: boolean) => open(columns ? 'columns' : undefined)
  const {
    layout: { columns, frozen },
    change,
    active,
    count,
    choose,
    error,
  } = settings
  const labels = new Map<string, string>(fields.map((field) => [field.id, field.label]))
  return (
    <>
      <div className="ao-grid-tools">
        <select
          className="ao-input"
          aria-label="Grid view"
          value={active}
          disabled={busy}
          onChange={(e) => choose(Number(e.currentTarget.value))}
        >
          {Array.from({ length: count }, (_, i) => (
            <option key={i} value={i}>
              View {i + 1}
            </option>
          ))}
        </select>
        {outline === undefined ? null : <Press says="Outline" off={busy} onPress={outline} />}
        {board === undefined ? null : <Press says="Kanban" off={busy} onPress={board} />}
        {schedule === undefined ? null : (
          <>
            <Press says="Calendar" off={busy} onPress={() => schedule('calendar')} />
            <Press says="Gantt" off={busy} onPress={() => schedule('gantt')} />
            <Press says="Timeline" off={busy} onPress={() => schedule('timeline')} />
          </>
        )}
        <Press says="Columns" off={busy} onPress={() => show(!shown)} />
        <Press says="Details" off={busy} onPress={() => open(panel === 'detail' ? undefined : 'detail')} />
        <Press says="Filter" off={busy} onPress={() => open(panel === 'filters' ? undefined : 'filters')} />
        <Press says="Colors" off={busy} onPress={() => open(panel === 'colors' ? undefined : 'colors')} />
        <Press says="Group" off={busy} onPress={() => open(panel === 'groups' ? undefined : 'groups')} />
        {settings.layout.group === undefined ? null : (
          <Press says="Dashboard" off={busy} onPress={() => open(panel === 'dashboard' ? undefined : 'dashboard')} />
        )}
        {settings.layout.group === undefined ? null : (
          <Press
            says="Clear groups"
            off={busy}
            onPress={() => {
              settings.group(undefined)
              open(undefined)
            }}
          />
        )}
        {fields.some((field) => field.kind === 'duration') ? (
          <ElapsedUnits unit={settings.layout.unit ?? 'hours'} set={settings.unit} />
        ) : null}
        {settings.layout.filter === undefined ? (
          <small>Private to this tab</small>
        ) : (
          <Press
            says="Clear filters"
            off={busy}
            onPress={() => {
              settings.filter(undefined)
              open(undefined)
            }}
          />
        )}
        {error === undefined ? null : <span role="alert">{error}</span>}
      </div>
      {panel === 'dashboard' && settings.layout.group !== undefined && !busy ? (
        <DashboardSettings
          key={active}
          initialLayout={settings.layout.dashboard}
          close={() => open(undefined)}
          save={(layout) => {
            settings.dashboard(layout)
            open(undefined)
          }}
        />
      ) : null}
      {panel === 'colors' && !busy ? (
        <RecordColors
          key={active}
          table={table}
          columns={columns}
          initialRules={settings.layout.rules}
          close={() => open(undefined)}
          apply={(rules) => {
            settings.colors(rules)
            open(undefined)
          }}
        />
      ) : null}
      {panel === 'detail' && !busy ? (
        <DetailLayout
          key={active}
          fields={fields}
          initialLayout={settings.layout}
          cancel={() => open(undefined)}
          apply={(detail) => {
            settings.detail(detail)
            open(undefined)
          }}
        />
      ) : null}
      {panel === 'groups' && !busy ? (
        <GroupRecords
          key={active}
          fields={fields.filter((f) => columns.includes(f.id))}
          initialGroup={settings.layout.group}
          close={() => open(undefined)}
          apply={(group) => {
            settings.group(group)
            open(undefined)
          }}
        />
      ) : null}
      {panel === 'filters' && !busy ? (
        <FilterRecords
          key={active}
          table={table}
          initialFilter={settings.layout.filter}
          close={() => open(undefined)}
          apply={(filter) => {
            settings.filter(filter)
            open(undefined)
          }}
        />
      ) : null}
      {shown && !busy ? (
        <section className="ao-column-picker" aria-label="Columns">
          <div className="ao-grid-tools">
            <Press says="New view" icon="plus" off={count >= 50} onPress={settings.add} />
            <Press says="Remove view" off={count === 1} onPress={settings.remove} />
            <Press says="Done" look="main" onPress={() => show(false)} />
          </div>
          <label>
            Frozen columns
            <select
              aria-label="Frozen columns"
              className="ao-input"
              value={frozen}
              onChange={(event) => change(columns, Number(event.currentTarget.value))}
            >
              {Array.from({ length: columns.length + 1 }, (_, i) => (
                <option key={i} value={i}>
                  {i}
                </option>
              ))}
            </select>
          </label>
          {[...columns, ...fields.map((f) => f.id).filter((id) => !columns.includes(id))].map((id, i) => {
            const name = labels.get(id) ?? id
            const visible = i < columns.length
            return (
              <div className="ao-grid-tools" key={id}>
                <label>
                  <input
                    type="checkbox"
                    aria-label={'Show ' + name}
                    checked={visible}
                    disabled={visible && columns.length === 1}
                    onChange={() => change(visible ? columns.filter((key) => key !== id) : [...columns, id])}
                  />
                  {name}
                </label>
                {visible ? (
                  <>
                    <button
                      type="button"
                      aria-label={'Move ' + name + ' left'}
                      disabled={i === 0}
                      onClick={() => change(rearrange(columns, i, i - 1))}
                    >
                      ←
                    </button>
                    <button
                      type="button"
                      aria-label={'Move ' + name + ' right'}
                      disabled={i === columns.length - 1}
                      onClick={() => change(rearrange(columns, i, i + 1))}
                    >
                      →
                    </button>
                  </>
                ) : null}
              </div>
            )
          })}
        </section>
      ) : null}
    </>
  )
}
