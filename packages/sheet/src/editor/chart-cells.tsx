import { useState, type ReactNode } from 'react'
import { ChartGrid, Chosen, dataOfGrid, Part, Press, setChartData, sourceOf, Written, type ChartFacts } from '@office/draw/editor'
import { CellsEntry, chosenCells } from './cells-entry.tsx'
import { withSheet } from './command-edits.ts'
import type { Open } from './panel-fields.tsx'

interface Given extends Open { readonly facts: ChartFacts; readonly chart: string; readonly off: boolean }
type Change = Readonly<Record<string, unknown>>
interface Source { readonly labels?: unknown; readonly series?: readonly Change[]; readonly points?: readonly Change[] }
function FromCells({ view, chart, off, initialSeries }: Pick<Given, 'view' | 'chart' | 'off'> & { readonly initialSeries: 'rows' | 'columns' }): ReactNode {
  const [cells, setCells] = useState(() => chosenCells(view)), [series, setSeries] = useState(initialSeries)
  const go = (): void => { view.edit([setChartData(chart, { range: withSheet(view, cells), seriesIn: series })], 'Take the numbers of a chart from cells') }
  return <><CellsEntry view={view} says="Cells with the labels and the numbers" value={cells} onChange={setCells} /><Chosen says="Each series is in" value={series} options={[{ value: 'columns', says: 'A column' }, { value: 'rows', says: 'A row' }]} off={off} onChoose={setSeries} /><div className="ao-panel-buttons"><Press says="Use these cells" look="plain" off={off || cells.trim() === ''} onPress={go} /></div></>
}
export function ChartCells({ view, facts, chart, off }: Given): ReactNode {
  const source: Source | undefined = sourceOf(facts), given = facts.series.filter((s) => !s.derived), upright = facts.series.some((s) => /!?([A-Z]+)\d+:\1\d+$/.test(s.cells?.values ?? ''))
  const send = (data: Source, says: string): void => { view.edit([setChartData(chart, data)], says) }
  const change = (at: number, to: Change): void => { if (source?.series !== undefined) send({ ...source, series: source.series.map((s, i) => (i === at ? { ...s, ...to } : s)) }, 'Change the cells of a series'); else if (source?.points !== undefined) send({ ...source, points: source.points.map((s, i) => (i === at ? { ...s, ...to } : s)) }, 'Change the cells of a series') }
  const ranges = (text: string, put: (range: string) => void): void => { if (text.trim() !== '') put(withSheet(view, text)) }
  return <Part title="Numbers">
    {source === undefined ? <><p className="ao-quiet">These numbers stand in the chart itself, and not in cells</p><ChartGrid key={`${chart} ${facts.grid.heads.length} ${facts.grid.rows.length}`} grid={facts.grid} off={off} onSave={(grid) => view.edit([setChartData(chart, dataOfGrid(grid))], 'Change the numbers of a chart')} /></>
      : <>{facts.grid.kind === 'dots' ? null : <Written says="Labels" value={facts.labelCells ?? ''} hint="Revenue!A2:A7" off={off} onDone={(text) => { ranges(text, (labels) => { send({ ...source, labels }, 'Change the labels of a chart') }) }} />}
        {given.map(({ name, cells }, i) => (cells === undefined ? null : <div key={`${i + 1}`} className="ao-stack ao-series-cells"><b>{name}</b>{cells.x === undefined ? null : <Written says="Across" value={cells.x} off={off} onDone={(text) => { ranges(text, (x) => { change(i, { x }) }) }} />}
          <Written says={cells.x === undefined ? 'Numbers' : 'Up'} value={cells.values} off={off} onDone={(text) => { ranges(text, (values) => { change(i, cells.x === undefined ? { values } : { y: values }) }) }} />{cells.size === undefined ? null : <Written says="Size" value={cells.size} off={off} onDone={(text) => { ranges(text, (size) => { change(i, { size }) }) }} />}</div>))}</>}
    <FromCells view={view} chart={chart} off={off} initialSeries={upright ? 'columns' : 'rows'} />
  </Part>
}
