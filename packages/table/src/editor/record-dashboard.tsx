import { useState } from 'react'
import { isRefusal, type DashboardLayout, type RecordGroup, type RecordBar } from '@office/core'
import { Press } from '@office/draw/editor'
import { reportForRows } from '../read/record-report.ts'
import type { ProjectedRow } from '../read/private-rows.ts'

export function DashboardSettings({
  initialLayout,
  save,
  close,
}: {
  readonly initialLayout: DashboardLayout | undefined
  readonly save: (layout: DashboardLayout | undefined) => void
  readonly close: () => void
}) {
  const [bars, setBars] = useState(initialLayout?.widgets.includes('bars') ?? true)
  const [metric, setMetric] = useState(initialLayout?.widgets.includes('metric') ?? true)
  const [first, setFirst] = useState(initialLayout?.widgets[0] === 'metric')
  const submit = () => {
    if (bars && metric) save({ widgets: first ? ['metric', 'bars'] : ['bars', 'metric'] })
    else if (bars || metric) save({ widgets: [bars ? 'bars' : 'metric'] })
  }
  return (
    <section className="ao-column-picker ao-report-picker" aria-label="Dashboard widgets">
      <strong>Dashboard</strong>
      <small>The chart and metric follow this view’s groups and filters.</small>
      <label>
        <input type="checkbox" checked={bars} onChange={(e) => setBars(e.currentTarget.checked)} /> Bar chart
      </label>
      <label>
        <input type="checkbox" checked={metric} onChange={(e) => setMetric(e.currentTarget.checked)} /> Summary metric
      </label>
      <label>
        <input
          type="checkbox"
          checked={first}
          disabled={!metric || !bars}
          onChange={(e) => setFirst(e.currentTarget.checked)}
        />{' '}
        Metric first
      </label>
      <div className="ao-record-actions">
        {initialLayout === undefined ? null : <Press says="Hide dashboard" onPress={() => save(undefined)} />}
        <Press says="Cancel" onPress={close} />
        <Press says="Show dashboard" look="main" off={!metric && !bars} onPress={submit} />
      </div>
    </section>
  )
}

const size = 12
function count(n: number) {
  return String(n) + (n === 1 ? ' record' : ' records')
}
function label({ path }: RecordBar) {
  return path
    .map(({ key }) =>
      key === null ? 'Unset' : key === true ? 'Yes' : key === false ? 'No' : key === '' ? 'Empty text' : String(key),
    )
    .join(' / ')
}
export function RecordDashboardView({
  layout,
  group,
  rows,
}: {
  readonly layout: DashboardLayout
  readonly group: RecordGroup
  readonly rows: readonly ProjectedRow[]
}) {
  const [offset, move] = useState(0)
  const report = reportForRows(
    rows,
    group,
    layout.widgets.includes('bars') ? { ...layout, offset, limit: size } : layout,
  )
  if (isRefusal(report))
    return (
      <div role="alert">
        {report.message}
        {offset === 0 ? null : <Press says="First groups" onPress={() => move(0)} />}
      </div>
    )
  return (
    <section className="ao-record-report" aria-label="Record dashboard">
      {report.widgets.map((widget) => {
        if (widget.kind === 'metric')
          return (
            <div className="ao-record-metric" key={widget.kind} role="group" aria-label="Metric">
              <small>Matching records</small>
              <strong>{widget.elapsed ?? count(widget.count)}</strong>
              {widget.elapsed === undefined ? null : <span>{count(widget.count)}</span>}
            </div>
          )
        const peak = Math.max(1, ...widget.items.map((item) => item.seconds ?? item.count))
        return (
          <figure key={widget.kind} aria-label="Group totals">
            <figcaption>Group totals · {widget.total}</figcaption>
            {widget.items.map((item, i) => {
              const title = label(item)
              const value = item.seconds ?? item.count
              return (
                <div className="ao-record-bar-value" key={i}>
                  <span title={title}>{title}</span>
                  <meter value={value} min={0} max={peak} aria-label={title} />
                  <span>
                    {item.elapsed === undefined ? count(item.count) : item.elapsed + ' · ' + count(item.count)}
                  </span>
                </div>
              )
            })}
            {widget.total > size ? (
              <div className="ao-record-actions">
                <Press says="Previous groups" off={offset === 0} onPress={() => move(offset - size)} />
                <span>
                  {offset + 1}–{offset + widget.items.length} of {widget.total}
                </span>
                <Press
                  says="Next groups"
                  off={offset + widget.items.length >= widget.total}
                  onPress={() => move(offset + size)}
                />
              </div>
            ) : null}
          </figure>
        )
      })}
    </section>
  )
}
