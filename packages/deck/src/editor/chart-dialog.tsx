import { useState, type ReactNode } from 'react'
import { chartKinds, type ChartKind } from '@office/draw'
import { chartKindNames, Chosen, Entry, firstNumbers, Press, Question } from '@office/draw/editor'
import { cancel, close } from './dialog-buttons.tsx'
import type { Open } from './panel-fields.tsx'
import { pastedMekko, type MekkoOrder } from './mekko-input.ts'
import { pastedPareto } from './pareto-input.ts'
import { addChart, addMekko, addShape } from './raw-edits.ts'
import { CalendarFields, initialCalendar, pastedTimeline } from './timeline-input.tsx'

const firstNumbersOf = (kind: ChartKind): (typeof firstNumbers)[keyof typeof firstNumbers] =>
  kind === 'bridge' ||
  kind === 'football_field' ||
  kind === 'gauge' ||
  kind === 'candlestick' ||
  kind === 'high_low_close'
    ? firstNumbers[kind]
    : kind === 'scatter'
      ? firstNumbers.points
      : kind === 'bubble'
        ? firstNumbers.bubbles
        : ['pie', 'doughnut', 'growth_line', 'funnel', 'treemap', 'sunburst'].includes(kind)
          ? firstNumbers.one
          : firstNumbers.table
export function ChartDialog({ view }: Open): ReactNode {
  const [kind, setKind] = useState<ChartKind | 'timeline' | 'mekko' | 'marimekko' | 'pareto'>('column'),
    [title, setTitle] = useState('')
  const [calendar, setCalendar] = useState(initialCalendar)
  const preview = kind === 'timeline' ? pastedTimeline(calendar) : undefined
  const [categories, setCategories] = useState('Issue,Cases\nDelivery,2\nQuality,5\nBilling,3'),
    [percent, setPercent] = useState('')
  const ranking = kind === 'pareto' ? pastedPareto(categories, percent) : undefined
  const units = useState('Region,Width,Price\nNorth,2,5\nSouth,3,10')
  const shares = useState('Region,Base,New\nEast,30,10\nWest,10,50')
  const weighted = useState('Region,Width,Base,New\nEast,1,30,10\nWest,1,10,50')
  const [basis, setBasis] = useState<'totals' | 'column'>('totals'),
    [direction, setDirection] = useState('vertical')
  const [order, setOrder] = useState<MekkoOrder>('input'),
    [cutoff, setCutoff] = useState('')
  const source = kind === 'mekko' ? 'units' : basis,
    [data, setData] = source === 'units' ? units : source === 'column' ? weighted : shares
  const options = [
    ...chartKinds.map((value) => ({ value, says: chartKindNames[value] })),
    { value: 'timeline', says: 'Project timeline' } as const,
    { value: 'pareto', says: 'Pareto' } as const,
    { value: 'mekko', says: 'Mekko with units' } as const,
    { value: 'marimekko', says: 'Marimekko · percentage' } as const,
  ]
  const input =
    kind === 'mekko'
      ? pastedMekko(data, 'units', order, cutoff)
      : kind === 'marimekko'
        ? pastedMekko(data, basis)
        : undefined
  const go = (): void => {
    const { width, height } = view.deck.size
    const position = { x: width * 0.06, y: height * 0.2, width: width * 0.88, height: height * 0.72 }
    if (kind === 'timeline') {
      if (typeof preview !== 'object') return
      const more = { timeline: preview.source, ...(title.trim() === '' ? {} : { name: title.trim() }) }
      if (view.editNew([addShape(view.choice.slide, kind, position, more)], 'Add a project timeline')) close(view)
      return
    }
    if (kind === 'pareto') {
      if (typeof ranking !== 'object') return
      close(view)
      if (
        view.editNew(
          [{ ...addChart(view.choice.slide, 'combo', ranking.data, title.trim()), pareto: ranking.pareto }],
          'Add a Pareto chart',
        ) &&
        view.panel !== 'chart'
      )
        view.openPanel('chart')
      return
    }
    if (kind === 'mekko' || kind === 'marimekko') {
      if (typeof input !== 'object') return
      if (
        view.editNew([addMekko(view.choice.slide, input, position, direction === 'horizontal', title)], 'Add a Mekko')
      )
        close(view)
      return
    }
    close(view)
    if (
      view.editNew([addChart(view.choice.slide, kind, firstNumbersOf(kind), title.trim())], 'Add a chart') &&
      view.panel !== 'chart'
    )
      view.openPanel('chart')
  }
  return (
    <Question
      title="Add a chart"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press
            says="Add"
            look="main"
            off={typeof preview === 'string' || typeof input === 'string' || typeof ranking === 'string'}
            onPress={go}
          />
        </>
      }
    >
      <div className="ao-stack">
        <Chosen says="Kind" value={kind} options={options} onChoose={setKind} />
        {preview !== undefined ? (
          <>
            <Entry says="Group name" value={title} hint="Timeline" onChange={setTitle} />
            <CalendarFields draft={calendar} change={setCalendar} preview={preview} />
          </>
        ) : kind === 'pareto' ? (
          <>
            <Entry says="Title" value={title} hint="No title" onChange={setTitle} />
            <Entry says="Threshold percent" kind="number" value={percent} hint="Optional" onChange={setPercent} />
            <p className="ao-quiet">
              Paste categories and amounts with headings. The chart ranks them and draws the cumulative percentage on
              the right axis.
            </p>
            <label className="ao-stack">
              Category data
              <textarea
                className="ao-input"
                rows={6}
                spellCheck={false}
                value={categories}
                onChange={(event) => {
                  setCategories(event.currentTarget.value)
                }}
              />
            </label>
            {typeof ranking === 'string' ? <p role="alert">{ranking}</p> : null}
          </>
        ) : input === undefined ? (
          <>
            <Entry says="Title" value={title} hint="No title" onChange={setTitle} />
            <p className="ao-quiet">
              It starts with example numbers. Type yours in the panel, or take them from a spreadsheet there
            </p>
          </>
        ) : (
          <>
            <Entry says="Group name" value={title} hint="Mekko" onChange={setTitle} />
            <Chosen
              says="Orientation"
              value={direction}
              options={[
                { value: 'vertical', says: 'Vertical' },
                { value: 'horizontal', says: 'Horizontal' },
              ]}
              onChoose={setDirection}
            />
            {kind === 'marimekko' ? (
              <Chosen
                says="Widths from"
                value={basis}
                options={[
                  { value: 'totals', says: 'Category totals' },
                  { value: 'column', says: 'Second column' },
                ]}
                onChoose={setBasis}
              />
            ) : null}
            {kind === 'mekko' ? (
              <div className="ao-pair">
                <Chosen
                  says="Category order"
                  value={order}
                  options={[
                    { value: 'input', says: 'As pasted' },
                    { value: 'width', says: 'Widest first' },
                    { value: 'total', says: 'Highest total first' },
                  ]}
                  onChoose={setOrder}
                />
                <Entry
                  says="Categories before Other"
                  kind="number"
                  value={cutoff}
                  hint="Keep all"
                  onChange={setCutoff}
                />
              </div>
            ) : null}
            <p>
              Paste cells with headings. Put categories first, {source === 'totals' ? '' : 'then widths, '}then one
              column per series. This creates editable shapes with no live data link.
            </p>
            <label className="ao-stack">
              Chart data
              <textarea
                className="ao-input"
                rows={6}
                spellCheck={false}
                value={data}
                onChange={(event) => {
                  setData(event.currentTarget.value)
                }}
              />
            </label>
            {typeof input === 'string' ? <p role="alert">{input}</p> : null}
          </>
        )}
      </div>
    </Question>
  )
}
