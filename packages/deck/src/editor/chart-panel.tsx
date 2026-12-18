import { useState, type ReactNode } from 'react'
import { plainChartKinds } from '@office/draw'
import { Colours, IconPress, Press, usePart } from '@office/draw/editor'
import { axisNames, dataOfGrid, type AxisFacts, type AxisName, type ChartFacts } from './chart-facts.ts'
import { ChartGrid } from './chart-grid.tsx'
import { chartKindNames } from './chart-kinds.data.ts'
import { Amount, Chosen, Empty, Part, Tick, Written, type Open } from './panel-fields.tsx'
import { addSeries, moveSeries, removeSeries, setAxis, setChartData, setChartStyle, setChartText, setFinanceParts, setSeries } from './raw-edits.ts'
import { chartInkFor, useTheme } from './theme-ink.ts'

interface Charted extends Open { readonly facts: ChartFacts; readonly chart: string; readonly off: boolean }
const legends = [{ value: 'none', says: 'None' }, { value: 'right', says: 'Right' }, { value: 'left', says: 'Left' }, { value: 'top', says: 'Top' }, { value: 'bottom', says: 'Bottom' }, { value: 'corner', says: 'Corner' }] as const
const blanks = [{ value: 'gap', says: 'A gap' }, { value: 'zero', says: 'Zero' }, { value: 'joined', says: 'A line across' }] as const
const contents = [{ value: 'none', says: 'None' }, { value: 'value', says: 'Numbers' }, { value: 'percent', says: 'Percent' }, { value: 'category', says: 'Labels' }, { value: 'series', says: 'Names' }] as const
const kindsInSeries = [{ value: 'column', says: 'Columns' }, { value: 'line', says: 'Line' }, { value: 'area', says: 'Area' }] as const
const axisTitles: Readonly<Record<AxisName, string>> = { labels: 'Label axis', values: 'Number axis', second_values: 'Second number axis' }
const units = [{ value: 'none', says: 'As they are' }, { value: '1000', says: 'Thousands' }, { value: '1000000', says: 'Millions' }, { value: '1000000000', says: 'Billions' }] as const
const places = [{ value: 'next', says: 'Beside the axis' }, { value: 'low', says: 'At the low end' }, { value: 'high', says: 'At the high end' }, { value: 'none', says: 'None' }] as const

function Whole({ view, facts, chart, off }: Charted): ReactNode {
  const kind = plainChartKinds.find((k) => k === facts.kind), options = plainChartKinds.filter((k) => (k === 'scatter' || k === 'bubble') === (facts.grid.kind === 'dots')).map((value) => ({ value, says: chartKindNames[value] })), theme = useTheme(view), labels = facts.series[0]?.labels ?? [], now = contents.find((c) => labels.some((l) => l === c.value))?.value ?? 'none'
  return <Part title="Chart">
    {facts.finance === undefined ? <Chosen says="Kind" value={kind ?? 'own'} options={kind === undefined ? [{ value: 'own' as const, says: 'Mixed' }, ...options] : options} off={off} onChoose={(next) => { if (next !== 'own') view.edit([setSeries(chart, 'all', { kind: next })], 'Change the kind of chart') }} /> : <p className="ao-quiet">{chartKindNames[facts.finance === 'bridge' || facts.finance === 'football_field' ? facts.finance : facts.finance === 'growth' ? 'growth_line' : 'stacked_with_totals']}</p>}
    <Written says="Title" value={facts.title} hint="No title" off={off} onDone={(title) => { view.edit([setChartText(chart, { title: title.trim() === '' ? null : title })], 'Title of the chart') }} />
    <div className="ao-pair"><Chosen says="Legend" value={facts.legend} options={legends} off={off} onChoose={(legend) => { view.edit([setChartText(chart, { legend: legend === 'none' ? null : legend })], 'Legend') }} /><Chosen says="Shown on the marks" value={now} options={contents} off={off} onChoose={(shows) => { view.edit([setChartText(chart, { labels: shows === 'none' ? null : { shows: [shows] } })], 'Labels') }} /></div>
    <Tick says="Table of the numbers below" on={facts.table} off={off} onTurn={(table) => { view.edit([setChartText(chart, { table })], 'Table below the chart') }} />
    <div className="ao-pair"><Chosen says="Empty cells are" value={facts.blanks} options={blanks} off={off} onChoose={(next) => { view.edit([setChartStyle(chart, { blanks: next })], 'Empty cells') }} /><Amount says="Text size" unit="pt" value={undefined} off={off} least={1} most={400} onDone={(size) => { view.edit([setChartStyle(chart, { size })], 'Text size in the chart') }} /></div>
    {facts.gap === undefined ? null : <Amount says="Between the bars" unit="%" value={facts.gap} off={off} least={0} most={500} onDone={(gap) => { view.edit([setChartStyle(chart, { gap })], 'Room between the bars') }} />}
    <div className="ao-row"><span>Background</span><Colours says="Background of the chart" icon="fill" value={undefined} none="None" off={off} theme={theme.map((t) => t.colour)} onChoose={(colour) => { view.edit([setChartStyle(chart, { background: colour === null ? 'none' : chartInkFor(theme, colour) })], 'Background of the chart') }} /></div>
    {facts.notes.map((note) => <p key={note} className="ao-quiet">{note}</p>)}
  </Part>
}
function Series({ view, facts, chart, off }: Charted): ReactNode {
  const [open, setOpen] = useState(0), theme = useTheme(view), one = facts.series[open], { finance } = facts, fixed = finance === 'bridge' || finance === 'football_field', plain = facts.grid.kind === 'table' && ['column', 'line', 'area'].includes(one?.kind ?? '')
  if (one === undefined) return null
  const n = open + 1, set = (to: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setSeries(chart, n, to)], says) }, dots = facts.grid.kind === 'dots'
  return <Part title="Series">
    <Chosen says="Series" value={String(open)} options={facts.series.map((s, i) => ({ value: String(i), says: s.name }))} onChoose={(value) => { setOpen(Number(value)) }} />
    <Written key={`${n} ${one.name}`} says="Name" value={one.name} off={off || fixed} onDone={(name) => { set({ name }, 'Rename a series') }} />
    <div className="ao-row"><span>Colour</span><Colours says="Colour of the series" icon="fill" value={undefined} off={off} theme={theme.map((t) => t.colour)} onChoose={(colour) => { if (colour !== null) set({ colour: chartInkFor(theme, colour) }, 'Colour of a series') }} /></div>
    {plain && !fixed ? <div className="ao-pair"><Chosen says="Drawn as" value={kindsInSeries.find((k) => k.value === one.kind)?.value ?? 'column'} options={kindsInSeries} off={off || facts.series.length < 2} onChoose={(kind) => { set({ kind }, 'Change the kind of a series') }} /><Chosen says="Measured on" value={one.axis} options={[{ value: 'first', says: 'First axis' }, { value: 'second', says: 'Second axis' }]} off={off || facts.series.length < 2} onChoose={(axis) => { set({ axis }, 'Change the axis of a series') }} /></div> : null}
    {one.kind === 'line' || dots ? <div className="ao-pair"><Amount says="Line width" unit="pt" value={undefined} least={0} most={50} off={off} onDone={(width) => { set({ width }, 'Line width') }} /><Tick says="Smooth" on={one.smooth} off={off} onTurn={(smooth) => { set({ smooth }, 'Smooth line') }} /></div> : null}
    <div className="ao-sides"><IconPress says="Move before" icon="left" off={off || fixed || open === 0} onPress={() => { if (view.edit([moveSeries(chart, n, n - 1)], 'Move a series')) setOpen(open - 1) }} /><IconPress says="Move after" icon="right" off={off || fixed || open >= facts.series.length - 1} onPress={() => { if (view.edit([moveSeries(chart, n, n + 1)], 'Move a series')) setOpen(open + 1) }} /><IconPress says="Delete the series" icon="bin" off={off || fixed || facts.series.length < 2} onPress={() => { if (view.edit([removeSeries(chart, n)], 'Delete a series')) setOpen(Math.max(0, open - 1)) }} />
      {dots || fixed ? null : <Press says="Add its average" look="plain" off={off} onPress={() => { view.edit([addSeries(chart, { straight: { averageOf: n, name: `Average of ${one.name}` } })], 'Add an average line') }} />}</div>
  </Part>
}
function AxisPart({ view, chart, off, name, axis }: Charted & { readonly name: AxisName; readonly axis: AxisFacts }): ReactNode {
  const set = (to: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setAxis(chart, name, to)], says) }, numbers = name !== 'labels', unit = units.find((u) => u.value === String(axis.unit ?? 'none'))?.value ?? 'none', limit = (says: string, key: 'least' | 'most' | 'every'): ReactNode => <Written says={says} value={axis[key] === undefined ? '' : String(axis[key])} hint="Automatic" off={off} onDone={(text) => { const n = Number(text); if (text.trim() === '' || Number.isFinite(n)) set({ [key]: text.trim() === '' ? null : n }, says) }} />
  return <Part title={axisTitles[name]}>
    <Written says="Title" value={axis.title} hint="No title" off={off} onDone={(title) => { set({ title: title.trim() === '' ? null : title }, 'Title of an axis') }} />
    {numbers ? <><div className="ao-thirds">{limit('Least', 'least')}{limit('Most', 'most')}{limit('Step', 'every')}</div><div className="ao-pair"><Written says="Number format" value={axis.format} hint="Automatic" off={off} onDone={(format) => { set({ format: format.trim() === '' ? null : format }, 'Number format of an axis') }} /><Chosen says="Show numbers in" value={unit} options={units} off={off} onChoose={(value) => { set(value === 'none' ? { unit: null } : { unit: Number(value), unitShown: true }, 'Unit of an axis') }} /></div></> : null}
    <Chosen says="Labels stand" value={axis.labels} options={places} off={off} onChoose={(labels) => { set({ labels }, 'Labels of an axis') }} />
    <div><Tick says="Show this axis" on={axis.shown} off={off} onTurn={(shown) => { set({ shown }, 'Show an axis') }} /><Tick says="Grid lines" on={axis.grid} off={off} onTurn={(on) => { set({ gridlines: on ? 'quiet' : 'none' }, 'Grid lines') }} />{numbers ? <Tick says="Log scale" on={axis.log} off={off} onTurn={(on) => { set({ log: on ? 10 : null }, 'Log scale') }} /> : null}<Tick says="The other way round" on={axis.backwards} off={off} onTurn={(backwards) => { set({ backwards }, 'Turn an axis round') }} /></div>
  </Part>
}
function Finance({ view, facts, chart, off }: Charted): ReactNode {
  const { finance, points, totals, growth } = facts
  if (finance === 'bridge') return <Part title="Bars that are totals"><div>{points.map((point, i) => <Tick key={`${i + 1} ${point}`} says={point === '' ? `Bar ${i + 1}` : point} on={totals.includes(point)} off={off} onTurn={(on) => { view.edit([setFinanceParts(chart, { totals: points.flatMap((p, k) => ((k === i ? on : totals.includes(p)) ? [k + 1] : [])) })], 'Totals of a bridge') }} />)}</div></Part>
  if (finance !== 'growth' || growth === undefined) return null
  const options = points.map((point, i) => ({ value: String(i + 1), says: point })), at = (name: string): string => String(points.indexOf(name) + 1)
  return <Part title="Growth arrow"><div className="ao-pair"><Chosen says="From" value={at(growth.from)} options={options} off={off} onChoose={(from) => { view.edit([setFinanceParts(chart, { growth: { from: Number(from) } })], 'Growth arrow') }} /><Chosen says="To" value={at(growth.to)} options={options} off={off} onChoose={(to) => { view.edit([setFinanceParts(chart, { growth: { to: Number(to) } })], 'Growth arrow') }} /></div></Part>
}
export function ChartPanel({ view }: Open): ReactNode {
  const facts = usePart(view.followers, 'state', () => view.facts.chart), off = !usePart(view.followers, 'state', () => view.canEdit), chart = usePart(view.followers, 'state', () => view.addresses[0])
  if (facts === undefined || chart === undefined) return <Empty>Click a chart to change it</Empty>
  if (!facts.editable) return <Empty>{facts.why} It is kept as it is</Empty>
  const given = { view, facts, chart, off }
  return <>
    <Whole {...given} />
    <Part title="Numbers">{facts.linked ? <p className="ao-quiet">These numbers come from a spreadsheet. Typing here ends that link</p> : null}<ChartGrid key={`${chart} ${facts.grid.heads.length} ${facts.grid.rows.length}`} grid={facts.grid} off={off} onSave={(grid) => view.edit([setChartData(chart, dataOfGrid(grid))], 'Change the numbers of a chart')} /><div className="ao-sides"><Press says="Take them from a spreadsheet" look="plain" off={off} onPress={() => { view.openDialog('fileLink') }} /></div></Part>
    <Finance {...given} /><Series key={`${chart} series`} {...given} />
    {axisNames.map((name) => { const axis = facts.axes[name]; return axis === undefined ? null : <AxisPart key={name} {...given} name={name} axis={axis} /> })}
  </>
}
