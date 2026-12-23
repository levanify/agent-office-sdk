import { useState, type ReactNode } from 'react'
import { chartKinds, type ChartKind } from '@office/draw'
import { chartKindNames, firstNumbers, Press, Question, usePart } from '@office/draw/editor'
import { editAndChooseChart } from './new-drawing.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { addChart, chartFromCells } from './raw-edits.ts'
import { SpreadsheetFinder } from './spreadsheet-finder.tsx'

const beginsWith: Readonly<Partial<Record<ChartKind, keyof typeof firstNumbers>>> = {
  bridge: 'bridge',
  football_field: 'football_field',
  gauge: 'gauge',
  candlestick: 'candlestick',
  high_low_close: 'high_low_close',
  scatter: 'points',
  bubble: 'bubbles',
  pie: 'one',
  doughnut: 'one',
  growth_line: 'one',
  funnel: 'one',
  treemap: 'one',
  sunburst: 'one',
}
export function ChartDialog({ view }: Open): ReactNode {
  const [kind, setKind] = useState<ChartKind>('column'),
    [title, setTitle] = useState(''),
    leave = (): void => {
      view.openDialog(undefined)
    }
  const go = (): void => {
    leave()
    editAndChooseChart(
      view,
      addChart({ after: view.over.to.block }, kind, firstNumbers[beginsWith[kind] ?? 'table'], title.trim()),
      'Add a chart',
    )
  }
  return (
    <Question
      title="Add a chart"
      onLeave={leave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={leave} />
          <Press says="Add" look="main" onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Chosen
          says="Kind"
          value={kind}
          options={chartKinds.map((value) => ({ value, says: chartKindNames[value] }))}
          onChoose={setKind}
        />
        <Entry says="Title" value={title} hint="No title" onChange={setTitle} />
        <p className="ao-quiet">
          It comes below this paragraph, with example numbers. Type yours in the panel, or take them from a spreadsheet
          there
        </p>
      </div>
    </Question>
  )
}
export function ChartCellsDialog({ view }: Open): ReactNode {
  const chart = usePart(view.followers, 'state', () => view.state.picture),
    [file, setFile] = useState(''),
    [cells, setCells] = useState(''),
    [seriesIn, setSeriesIn] = useState<'columns' | 'rows'>('columns'),
    leave = (): void => {
      view.openDialog(undefined)
    },
    range = cells.trim()
  const go = (): void => {
    leave()
    if (chart !== undefined)
      view.edit([chartFromCells(chart, file, range, seriesIn)], 'Take the numbers of a chart from a spreadsheet')
  }
  return (
    <Question
      title="Take the numbers from a spreadsheet"
      onLeave={leave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={leave} />
          <Press
            says="Link"
            look="main"
            off={chart === undefined || file === '' || !range.includes(':')}
            onPress={go}
          />
        </>
      }
    >
      <div className="ao-stack">
        <SpreadsheetFinder view={view} file={file} onFile={setFile} />
        <Entry says="Cells with the labels and the numbers" value={cells} hint="Revenue!A1:D6" onChange={setCells} />
        <Chosen
          says="Each series is in"
          value={seriesIn}
          options={[
            { value: 'columns', says: 'A column' },
            { value: 'rows', says: 'A row' },
          ]}
          onChoose={setSeriesIn}
        />
      </div>
    </Question>
  )
}
