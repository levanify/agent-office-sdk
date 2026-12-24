import type { ReactNode } from 'react'
import type { RawEdit } from '@office/core'
import type { ChartTarget } from '../../charts/chart-targets.ts'
import { plainChartKinds } from '../../charts/change-kind.ts'
import { Colours } from '../colours.tsx'
import { Amount, Chosen, Empty, Part, Tick, Written } from '../panel-fields.tsx'
import { AxisPart } from './axis-part.tsx'
import { setChartData, setChartStyle, setChartText, setSeries } from './chart-edits.ts'
import { axisNames, dataOfGrid, type ChartFacts } from './chart-facts.ts'
import { ChartGrid } from './chart-grid.tsx'
import { chartInkFor, type ChartInk } from './chart-ink.ts'
import { chartKindNames } from './chart-kinds.data.ts'
import { FinancePart } from './finance-part.tsx'
import { StockPart } from './stock-part.tsx'
import { MarkPart, SeriesPart } from './series-part.tsx'

export interface Charted {
  readonly picked?: ChartTarget | undefined
  readonly facts: ChartFacts
  readonly chart: string
  readonly off: boolean
  readonly theme: readonly ChartInk[]
  readonly send: (edits: readonly RawEdit[], says: string) => boolean
}
const legends = [
  { value: 'none', says: 'None' },
  { value: 'right', says: 'Right' },
  { value: 'left', says: 'Left' },
  { value: 'top', says: 'Top' },
  { value: 'bottom', says: 'Bottom' },
  { value: 'corner', says: 'Corner' },
] as const
const blanks = [
  { value: 'gap', says: 'A gap' },
  { value: 'zero', says: 'Zero' },
  { value: 'joined', says: 'A line across' },
] as const
const contents = [
  { value: 'none', says: 'None' },
  { value: 'value', says: 'Numbers' },
  { value: 'percent', says: 'Percent' },
  { value: 'category', says: 'Labels' },
  { value: 'series', says: 'Names' },
] as const
const financeNames = {
  bridge: chartKindNames.bridge,
  football_field: chartKindNames.football_field,
  growth: chartKindNames.growth_line,
  stacked_totals: chartKindNames.stacked_with_totals,
  gauge: chartKindNames.gauge,
} as const

function Whole({ facts, chart, off, send }: Charted): ReactNode {
  const kind = plainChartKinds.find((k) => k === facts.kind),
    options = plainChartKinds
      .filter((k) => {
        const dots = facts.grid.kind === 'dots'
        if ((k === 'scatter' || k === 'bubble') === dots) return true
        return facts.canSwitchPoints && (dots ? k !== 'pie' && k !== 'doughnut' : k === 'scatter')
      })
      .map((value) => ({ value, says: chartKindNames[value] })),
    labels = facts.series[0]?.labels ?? [],
    now = contents.find((c) => labels.some((l) => l === c.value))?.value ?? 'none'
  return (
    <Part title="Chart">
      {facts.finance === undefined ? (
        <Chosen
          says="Kind"
          value={kind ?? 'own'}
          options={kind === undefined ? [{ value: 'own' as const, says: 'Mixed' }, ...options] : options}
          off={off}
          onChoose={(next) => {
            if (next !== 'own') send([setSeries(chart, 'all', { kind: next })], 'Change the kind of chart')
          }}
        />
      ) : (
        <p className="ao-quiet">{financeNames[facts.finance]}</p>
      )}
      <Written
        says="Title"
        value={facts.title}
        hint="No title"
        off={off}
        onDone={(title) => {
          send([setChartText(chart, { title: title.trim() === '' ? null : title })], 'Title of the chart')
        }}
      />
      <div className="ao-pair">
        <Chosen
          says="Legend"
          value={facts.legend}
          options={legends}
          off={off || facts.gauge?.length === 1}
          onChoose={(legend) => {
            send([setChartText(chart, { legend: legend === 'none' ? null : legend })], 'Legend')
          }}
        />
        <Chosen
          says="Shown on the marks"
          value={now}
          options={contents}
          off={off || facts.gauge !== undefined}
          onChoose={(shows) => {
            send([setChartText(chart, { labels: shows === 'none' ? null : { shows: [shows] } })], 'Labels')
          }}
        />
      </div>
      <Tick
        says="Table of the numbers below"
        on={facts.table}
        off={off}
        onTurn={(table) => {
          send([setChartText(chart, { table })], 'Table below the chart')
        }}
      />
      {facts.notes.map((note) => (
        <p key={note} className="ao-quiet">
          {note}
        </p>
      ))}
    </Part>
  )
}
function Look({ facts, chart, off, theme, send }: Charted): ReactNode {
  const set = (to: Readonly<Record<string, unknown>>, says: string): void => {
    send([setChartStyle(chart, to)], says)
  }
  return (
    <Part title="Look">
      <div className="ao-row">
        <span>Background</span>
        <Colours
          says="Background of the chart"
          icon="fill"
          value={undefined}
          none="None"
          off={off}
          theme={theme.map((t) => t.colour)}
          onChoose={(colour) => {
            set({ background: colour === null ? 'none' : chartInkFor(theme, colour) }, 'Background of the chart')
          }}
        />
      </div>
      <div className="ao-pair">
        <Amount
          says="Text size"
          unit="pt"
          value={undefined}
          off={off}
          least={1}
          most={400}
          onDone={(size) => {
            set({ size }, 'Text size in the chart')
          }}
        />
        <Written
          says="Font"
          value=""
          hint="As the file"
          off={off}
          onDone={(font) => {
            if (font.trim() !== '') set({ font: font.trim() }, 'Font in the chart')
          }}
        />
      </div>
      {facts.areaBlanks === undefined ? null : (
        <Chosen
          says="Missing layers"
          value={facts.areaBlanks}
          options={[
            { value: 'office', says: 'Office default' },
            { value: 'gap', says: 'Gap in every layer' },
            { value: 'interpolate', says: 'Interpolate interior blanks' },
          ]}
          off={off}
          onChoose={(areaBlanks) => {
            set({ areaBlanks }, 'Missing layers')
          }}
        />
      )}
      {facts.stock === undefined ? (
        <Chosen
          says="Empty cells are"
          value={facts.blanks}
          options={blanks}
          off={off}
          onChoose={(next) => {
            set({ blanks: next }, 'Empty cells')
          }}
        />
      ) : null}
      {facts.bubbleSize === undefined ? null : (
        <div className="ao-pair">
          <Chosen
            says="Size represents"
            value={facts.bubbleSize}
            options={[
              { value: 'area', says: 'Area' },
              { value: 'diameter', says: 'Diameter' },
            ]}
            off={off}
            onChoose={(bubbleSize) => {
              set({ bubbleSize }, 'Bubble sizing')
            }}
          />
          <Amount
            says="Bubble scale"
            unit="%"
            value={facts.bubbleScale}
            off={off}
            least={0}
            most={300}
            onDone={(bubbleScale) => {
              set({ bubbleScale }, 'Scale bubbles')
            }}
          />
        </div>
      )}
      {facts.alignClusterLabels === undefined ? null : (
        <Tick
          says="Align outside labels"
          on={facts.alignClusterLabels}
          off={off}
          onTurn={(alignClusterLabels) => {
            set({ alignClusterLabels }, 'Align outside labels')
          }}
        />
      )}
      {facts.gap === undefined ? null : (
        <div className="ao-pair">
          <Amount
            says="Between the bars"
            unit="%"
            value={facts.gap}
            off={off}
            least={0}
            most={500}
            onDone={(gap) => {
              set({ gap }, 'Room between the bars')
            }}
          />
          <Amount
            says="Overlap"
            unit="%"
            value={facts.overlap ?? 0}
            off={off}
            least={-100}
            most={100}
            onDone={(overlap) => {
              set({ overlap }, 'Overlap of the bars')
            }}
          />
        </div>
      )}
      {facts.turned === undefined || facts.gauge !== undefined ? null : (
        <div className="ao-pair">
          <Amount
            says="First slice starts at"
            unit="°"
            value={facts.turned}
            off={off}
            least={0}
            most={360}
            onDone={(turned) => {
              set({ turned }, 'Turn the chart')
            }}
          />
          {facts.hole === undefined ? null : (
            <Amount
              says="Hole"
              unit="%"
              value={facts.hole}
              off={off}
              least={0}
              most={90}
              onDone={(hole) => {
                set({ hole }, 'Hole of the ring')
              }}
            />
          )}
        </div>
      )}
    </Part>
  )
}
export interface ChartPanelGiven extends Charted {
  readonly numbers?: ReactNode
  readonly source?: ReactNode
}
export function ChartPanel({ numbers, source, ...given }: ChartPanelGiven): ReactNode {
  const { facts, chart, off, send, picked } = given
  if (!facts.editable) return <Empty>{facts.why} It is kept as it is</Empty>
  const key = `${chart} ${picked?.series} ${picked?.point} ${picked?.seriesId} ${picked?.key}`
  const mark = facts.gauge === undefined ? <MarkPart key={`${key} mark`} {...given} /> : null
  return (
    <>
      {picked === undefined ? null : mark}
      <Whole {...given} />
      {numbers ?? (
        <Part title="Numbers">
          {facts.links.length > 0 ? (
            <p className="ao-quiet">These numbers come from a spreadsheet. Typing here ends that link</p>
          ) : null}
          <ChartGrid
            key={chart}
            links={facts.links}
            grid={facts.grid}
            off={off}
            onSave={(grid) => send([setChartData(chart, dataOfGrid(grid))], 'Change the numbers of a chart')}
          />
          {source}
        </Part>
      )}
      <FinancePart {...given} />
      <StockPart {...given} />
      {facts.gauge === undefined ? <SeriesPart key={`${key} series`} {...given} /> : null}
      {picked === undefined ? mark : null}
      {axisNames.map((name) => {
        const axis = facts.axes[name]
        return axis === undefined ? null : <AxisPart key={name} {...given} name={name} axis={axis} />
      })}
      <Look {...given} />
    </>
  )
}
