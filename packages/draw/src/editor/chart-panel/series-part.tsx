import { SeriesAnalysis } from './series-analysis.tsx'
import { useState, type ReactNode } from 'react'
import { Colours } from '../colours.tsx'
import { Amount, Chosen, Part, Tick, Written } from '../panel-fields.tsx'
import { IconPress, Press } from '../press.tsx'
import { addSeries, moveSeries, removeSeries, setChartStyle, setSeries } from './chart-edits.ts'
import { chartInkFor, dashes, shownInk } from './chart-ink.ts'
import type { Charted } from './chart-panel.tsx'

const kinds = [
  { value: 'column', says: 'Columns' },
  { value: 'line', says: 'Line' },
  { value: 'area', says: 'Area' },
] as const
const markers = [
  { value: 'none', says: 'None' },
  { value: 'circle', says: 'Circles' },
  { value: 'square', says: 'Squares' },
  { value: 'diamond', says: 'Diamonds' },
  { value: 'triangle', says: 'Triangles' },
  { value: 'dash', says: 'Dashes' },
  { value: 'x', says: 'Crosses' },
  { value: 'plus', says: 'Plus signs' },
  { value: 'star', says: 'Stars' },
] as const
const contents = [
  { value: 'none', says: 'None' },
  { value: 'value', says: 'Numbers' },
  { value: 'percent', says: 'Percent' },
  { value: 'category', says: 'Labels' },
  { value: 'series', says: 'Names' },
] as const
const standing = [
  { value: 'outside_end', says: 'Outside the end' },
  { value: 'inside_end', says: 'Inside the end' },
  { value: 'centre', says: 'In the middle' },
  { value: 'inside_base', says: 'At the foot' },
  { value: 'above', says: 'Above' },
  { value: 'below', says: 'Below' },
  { value: 'left', says: 'Left' },
  { value: 'right', says: 'Right' },
  { value: 'best', says: 'Where there is room' },
] as const
const standsFor: Readonly<Record<string, readonly string[]>> = {
  column: ['outside_end', 'inside_end', 'centre', 'inside_base'],
  bar: ['outside_end', 'inside_end', 'centre', 'inside_base'],
  line: ['above', 'below', 'left', 'right', 'centre'],
  dots: ['above', 'below', 'left', 'right', 'centre'],
  pie: ['best', 'outside_end', 'inside_end', 'centre'],
}
const automatic = { value: 'auto', says: 'Automatic' } as const

export function SeriesPart({ picked: initialMark, facts, chart, off, theme, send }: Charted): ReactNode {
  const [selected, select] = useState(initialMark?.seriesId)
  const at = Math.max(
      0,
      facts.series.findIndex((s) => s.seriesId === selected),
    ),
    one = facts.series[at],
    { finance } = facts,
    fixed = finance === 'bridge' || finance === 'football_field',
    dots = facts.grid.kind === 'dots',
    plain = !dots && ['column', 'line', 'area'].includes(one?.kind ?? '')
  if (one === undefined) return null
  const move = (to: number | undefined): void => {
    if (to !== undefined && send([moveSeries(chart, at + 1, to)], 'Move a series')) select(one.seriesId)
  }
  const n = at + 1,
    set = (to: Readonly<Record<string, unknown>>, says: string): void => {
      send([setSeries(chart, n, to)], says)
    },
    stacked = facts.kind.startsWith('stacked') || facts.kind.startsWith('percent') || finance === 'stacked_totals'
  const standFor = (
      standsFor[dots || facts.stock !== undefined ? 'dots' : facts.kind === 'pie' ? 'pie' : one.kind] ?? []
    ).filter((p) => !stacked || p !== 'outside_end'),
    stands = standing.filter((s) => standFor.includes(s.value)),
    shows = contents.find((c) => one.labels.includes(c.value))?.value ?? 'none'
  return (
    <Part title="Series">
      <Chosen
        says="Series"
        value={String(at)}
        options={facts.series.map((s, i) => ({ value: String(i), says: s.name }))}
        onChoose={(value) => {
          select(facts.series[Number(value)]?.seriesId)
        }}
      />
      {(facts.kind === 'stacked_area' || facts.kind === 'percent_area') && facts.series.length > 1 ? (
        <Press
          says="Reverse layers"
          look="plain"
          off={off}
          onPress={() => {
            if (send([moveSeries(chart, 'all', 'reverse')], 'Reverse layers')) select(one.seriesId)
          }}
        />
      ) : null}
      <Written
        key={`${n} ${one.name}`}
        says="Name"
        value={one.name}
        off={off || fixed}
        onDone={(name) => {
          set({ name: name.trim() === '' ? null : name }, 'Rename a series')
        }}
      />
      {facts.stock === undefined ? (
        <div className="ao-row">
          <span>Colour</span>
          <Colours
            says="Colour of the series"
            icon="fill"
            value={shownInk(theme, one.ink)}
            off={off}
            theme={theme.map((t) => t.colour)}
            onChoose={(colour) => {
              if (colour !== null) set({ colour: chartInkFor(theme, colour) }, 'Colour of a series')
            }}
          />
        </div>
      ) : null}
      {plain && !fixed ? (
        <div className="ao-pair">
          <Chosen
            says="Drawn as"
            value={kinds.find((k) => k.value === one.kind)?.value ?? 'column'}
            options={kinds}
            off={off || facts.series.length < 2}
            onChoose={(kind) => {
              set({ kind }, 'Change the kind of a series')
            }}
          />
          <Chosen
            says="Measured on"
            value={one.axis}
            options={[
              { value: 'first', says: 'First axis' },
              { value: 'second', says: 'Second axis' },
            ]}
            off={off || facts.series.length < 2}
            onChoose={(axis) => {
              set({ axis }, 'Change the axis of a series')
            }}
          />
        </div>
      ) : null}
      {one.kind === 'line' || dots ? (
        <>
          <div className="ao-pair">
            <Amount
              key={`${n} width`}
              says="Line width"
              unit="pt"
              value={one.width}
              least={0}
              most={50}
              off={off}
              onDone={(width) => {
                set({ width }, 'Line width')
              }}
            />
            <Chosen
              says="Line"
              value={dashes.find((d) => d.value === one.dash)?.value ?? 'solid'}
              options={dashes}
              off={off}
              onChoose={(dash) => {
                set({ dash }, 'Dashes of a line')
              }}
            />
          </div>
          <div className="ao-pair">
            <Chosen
              says="Markers"
              value={markers.find((m) => m.value === one.marker)?.value ?? 'auto'}
              options={one.marker === 'auto' ? [automatic, ...markers] : markers}
              off={off}
              onChoose={(marker) => {
                if (marker !== 'auto') set({ markers: marker }, 'Markers of a line')
              }}
            />
            <Tick
              says="Smooth"
              on={one.smooth}
              off={off}
              onTurn={(smooth) => {
                set({ smooth }, 'Smooth line')
              }}
            />
          </div>
        </>
      ) : null}
      {one.lineBlanks === undefined ? null : (
        <Chosen
          says="Missing values on this line"
          value={one.lineBlanks}
          options={[
            { value: 'chart', says: 'Follow chart' },
            { value: 'gap', says: 'Leave gaps' },
            { value: 'joined', says: 'Join across gaps' },
          ]}
          off={off}
          onChoose={(value) => {
            set({ lineBlanks: value === 'chart' ? null : value }, 'Missing values on this line')
          }}
        />
      )}
      {one.canFit ? <SeriesAnalysis key={JSON.stringify([n, one.analysis])} one={one} off={off} set={set} /> : null}
      <div className="ao-pair">
        <Chosen
          says="Labels"
          value={shows}
          options={contents}
          off={off}
          onChoose={(value) => {
            set({ labels: value === 'none' ? null : { shows: [value] } }, 'Labels of a series')
          }}
        />
        {shows === 'none' || stands.length === 0 ? null : (
          <Chosen
            says="Labels stand"
            value={stands.find((s) => s.value === one.labelPlace)?.value ?? 'auto'}
            options={one.labelPlace === undefined ? [automatic, ...stands] : stands}
            off={off}
            onChoose={(place) => {
              if (place !== 'auto') set({ labels: { place } }, 'Place of the labels')
            }}
          />
        )}
      </div>
      {shows === 'none' ? null : (
        <Written
          key={`${n} format`}
          says="Number format of the labels"
          value={one.labelFormat}
          hint="As the numbers"
          off={off}
          onDone={(format) => {
            set({ labels: { format: format.trim() === '' ? null : format } }, 'Number format of the labels')
          }}
        />
      )}
      <div className="ao-sides">
        <IconPress
          says="Move before"
          icon="left"
          off={off || fixed || one.steps?.earlier === undefined}
          onPress={() => move(one.steps?.earlier)}
        />
        <IconPress
          says="Move after"
          icon="right"
          off={off || fixed || one.steps?.later === undefined}
          onPress={() => move(one.steps?.later)}
        />
        <IconPress
          says="Delete the series"
          icon="bin"
          off={off || fixed || facts.series.length < 2}
          onPress={() => {
            if (send([removeSeries(chart, n)], 'Delete a series')) select(facts.series[at - 1]?.seriesId)
          }}
        />
        {dots || fixed ? null : (
          <Press
            says="Add its average"
            look="plain"
            off={off}
            onPress={() => {
              send(
                [addSeries(chart, { straight: { averageOf: n, name: `Average of ${one.name}` } })],
                'Add an average line',
              )
            }}
          />
        )}
      </div>
    </Part>
  )
}
const mostMarks = 200
export function MarkPart({ picked: initialMark, facts, chart, off, theme, send }: Charted): ReactNode {
  const [series, setSeriesShown] = useState((initialMark?.series ?? 1) - 1),
    [point, setPoint] = useState((initialMark?.point ?? 1) - 1),
    round = facts.kind === 'pie' || facts.kind === 'doughnut',
    n = Math.min(series, facts.series.length - 1) + 1,
    points = facts.series[n - 1]?.dots ?? facts.points,
    at = Math.min(point, points.length - 1) + 1
  if (points.length === 0 || facts.series.length === 0) return null
  const set = (to: Readonly<Record<string, unknown>>, says: string): void => {
    send([setSeries(chart, n, { points: [{ point: at, ...to }] })], says)
  }
  return (
    <Part title={round ? 'One slice' : 'One mark'}>
      {initialMark?.series === n && initialMark.point === at ? (
        <p className="ao-quiet">
          {facts.series[n - 1]?.name} · {points[at - 1]} · {initialMark.value} ·{' '}
          {initialMark.axis === 'second' ? 'Secondary' : 'Primary'} axis
        </p>
      ) : null}
      <div className="ao-pair">
        {facts.series.length < 2 ? null : (
          <Chosen
            says="In"
            value={String(n)}
            options={facts.series.map((s, i) => ({ value: String(i + 1), says: s.name }))}
            onChoose={(value) => {
              setSeriesShown(Number(value) - 1)
            }}
          />
        )}
        {points.length > mostMarks ? (
          <Amount
            key={`${n} point`}
            says={round ? 'Slice' : 'Mark'}
            value={at}
            least={1}
            most={points.length}
            off={false}
            onDone={(value) => {
              if (Number.isInteger(value)) setPoint(value - 1)
            }}
          />
        ) : (
          <Chosen
            says={round ? 'Slice' : 'Mark'}
            value={String(at)}
            options={points.map((p, i) => ({ value: String(i + 1), says: p === '' ? `Number ${i + 1}` : p }))}
            onChoose={(value) => {
              setPoint(Number(value) - 1)
            }}
          />
        )}
      </div>
      <div className="ao-row">
        <span>Colour</span>
        <Colours
          says={round ? 'Colour of the slice' : 'Colour of the mark'}
          icon="fill"
          value={undefined}
          none="As the series"
          off={off}
          theme={theme.map((t) => t.colour)}
          onChoose={(colour) => {
            set({ colour: colour === null ? null : chartInkFor(theme, colour) }, 'Colour of one mark')
          }}
        />
      </div>
      <Written
        key={`${n} ${at}`}
        says="Its own label"
        value=""
        hint="As the series"
        off={off}
        onDone={(label) => {
          if (label.trim() !== '') set({ label }, 'Label of one mark')
        }}
      />
      {round && (facts.kind !== 'pie' || n === 1) ? (
        <Chosen
          says="Pin slice end"
          off={off}
          value={facts.slicePin?.series === n && facts.slicePin.point === at ? String(facts.slicePin.endAt) : 'none'}
          options={[
            { value: 'none', says: 'Free' },
            { value: '0', says: 'Top' },
            { value: '90', says: 'Right' },
            { value: '180', says: 'Bottom' },
            { value: '270', says: 'Left' },
          ]}
          onChoose={(end) => {
            send(
              [
                setChartStyle(chart, {
                  slicePin: end === 'none' ? null : { series: n, point: at, endAt: Number(end) },
                }),
              ],
              'Align slice end',
            )
          }}
        />
      ) : null}
      {round ? (
        <Amount
          key={`${n} ${at} apart`}
          says="Apart from the rest"
          unit="%"
          value={undefined}
          least={0}
          most={400}
          off={off}
          onDone={(apart) => {
            set({ apart }, 'Move a slice out')
          }}
        />
      ) : null}
    </Part>
  )
}
