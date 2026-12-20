import { readSpot } from '../model/address.ts'
import { useState, type ReactNode } from 'react'
import { calendarOf, lower } from '@office/draw'
import { Chosen, Entry, Press, Tick, useRead } from '@office/draw/editor'
import { addressOfDrawing } from '../model/drawing-place.ts'
import { shownValue } from '../model/cell.ts'
import { measureTitles } from '../model/pivot-measures.ts'
import type { PivotInfo } from '../model/pivot-status.ts'
import { pivotDisplays, type Table } from '../model/sheet-parts.ts'
import { tableBox } from '../model/table-area.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setPivot } from './raw-edits.ts'

type Member = string | number | boolean | null
const key = (member: Member) => JSON.stringify(typeof member === 'string' ? lower(member) : member)
function optionsIn(book: WorkbookReader, table: Table, field: string, selected: readonly Member[]): readonly Member[] {
  const column = table.columns.find((c) => c.name === field)?.column
  if (column === undefined) return []
  const rangeSheet = readSpot(table.name)?.sheet
  const source = rangeSheet !== undefined ? book.sheetNamed(rangeSheet) : book.sheets.find((s) => s.parts.tables.some((t) => t.id === table.id))
  if (source === undefined) return []
  const data = tableBox(source, table)
  if (data === undefined) return []
  const all = new Map(selected.map((item) => [key(item), item]))
  for (let i = data.firstData; i <= data.lastData; i++) {
    const row = source.rows.keyAt(i)
    if (row === undefined) continue
    const member = shownValue(source.cell(row, column))
    if (typeof member === 'object' && member !== null) continue
    const id = key(member)
    if (!all.has(id)) all.set(id, member)
  }
  return [...all.values()]
}
function dateOptions(book: WorkbookReader, table: Table, field: string): readonly string[] {
  if (field === '') return []
  const dates = new Set<string>()
  for (const value of optionsIn(book, table, field, [])) {
    if (value === null) continue
    if (typeof value !== 'number' || value < 0 || value >= 2_958_466) return []
    const { year, month, day } = calendarOf(value, book.calculation.date1904)
    if (year > 9999 || day < 1 || year === 1900 && month === 2 && day === 29) return []
    dates.add(`${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`)
  }
  return [...dates].sort()
}

export function PivotAnalysis({ view, table, initialPivot, related }: Open & { readonly table: Table; readonly initialPivot: PivotInfo; readonly related: readonly PivotInfo[] }): ReactNode {
  const edit = useEditAsOpened(view)
  const [field, setField] = useState(initialPivot.filter?.field ?? ''), [members, setMembers] = useState<readonly Member[]>(initialPivot.filter?.members ?? [])
  const [date, setDate] = useState(initialPivot.dateWindow?.field ?? ''), [from, setFrom] = useState<string | undefined>(initialPivot.dateWindow?.from), [through, setThrough] = useState<string | undefined>(initialPivot.dateWindow?.through)
  const days = useRead(view.host, ({ reader }) => dateOptions(reader, table, date))
  const first = from ?? days[0] ?? '', last = through ?? days.at(-1) ?? ''
  const startDay = days.findIndex((d) => d >= first)
  const [showAs, setDisplay] = useState(initialPivot.showAs ?? 'value'), [owner, setOwner] = useState(initialPivot.filtersFrom ?? ''), [start, setStart] = useState(0)
  const [chart, setChart] = useState(initialPivot.chart ?? '')
  const charts = useRead(view.host, ({ reader }) => reader.sheets.filter((sheet) => sheet.visibility === 'visible').flatMap((sheet) =>
    sheet.parts.drawings.filter((drawing) => drawing.kind === 'chart').map((drawing) => addressOfDrawing(reader, drawing.id) ?? drawing.id)))
  const [calculate, setCalculate] = useState(initialPivot.expression !== undefined)
  const [formula, setFormula] = useState(initialPivot.expression?.formula ?? ''), [name, setName] = useState(initialPivot.expression?.name ?? '')
  const [scope, setScope] = useState(initialPivot.expression?.scope ?? 'group')
  const fields = [{ value: '', says: 'All' }, ...table.columns.map((c) => ({ value: c.name, says: c.name }))]
  const options = useRead(view.host, ({ reader }) => optionsIn(reader, table, field, initialPivot.filter?.field === field ? initialPivot.filter.members : []))
  const selected = new Set(members.map(key)), size = 10
  const controls = related.filter((p) => p.filtersFrom === initialPivot.at)
  const choices = related.filter((p) => p.at !== initialPivot.at && p.filtersFrom === undefined)
  const off = calculate && (name.trim() === '' || formula.trim() === '') || owner === '' && (field !== '' && (members.length === 0 || members.length > 1000) || date !== '' && (first === '' || last === '' || first > last))
  const apply = (): void => {
    const filter = field === '' ? null : { field, members }, dateWindow = date === '' ? null : { field: date, from: first, through: last }
    const settings = owner === '' ? { filter, dateWindow, filtersFrom: null } : { filtersFrom: owner }
    const expression = calculate ? { name, scope, formula } : null
    edit([setPivot({ at: initialPivot.at, showAs, expression, chart: chart === '' ? null : chart, ...settings })], 'Update pivot analysis')
  }
  return <details>
    <summary>Analyze {initialPivot.at}</summary>
    {charts.length === 0 && chart === '' ? null : <>
      <Chosen says="Linked chart" value={chart} options={[{ value: '', says: 'None' }, ...charts.map((value) => ({ value, says: value }))]} onChoose={setChart} />
      {chart === '' ? null : <p>The chart will use the filtered rows and columns, excluding grand totals.</p>}
    </>}
    <Tick says="Calculated measure" on={calculate} onTurn={setCalculate} />
    {calculate ? <>
      <Entry says="Calculation name" value={name} onChange={setName} />
      <Entry says="Measure formula" hint="([Sales]-[Cost])/[Sales]" value={formula} onChange={setFormula} />
      <Chosen says="Calculate" value={scope} onChoose={setScope} options={[{ value: 'group', says: 'On each subtotal' }, { value: 'row', says: 'On each source row' }]} />
      <p>Use column headings in brackets, numbers, parentheses and + − * /.</p>
    </> : null}
    <Chosen says="Show values as" value={showAs} onChoose={setDisplay} options={pivotDisplays.map((value) => ({ value, says: measureTitles[value] }))} />
    {controls.length > 0 ? <p>Filters also apply to {controls.map((p) => p.at).join(', ')}</p> : choices.length === 0 && owner === '' ? null :
      <Chosen says="Use filters from" options={[{ value: '', says: 'This pivot' }, ...choices.map((p) => ({ value: p.at, says: p.at }))]} value={owner} onChoose={setOwner} />}
    {owner === '' ? <>
    <Chosen says="Filter field" options={fields} value={field} onChoose={(next) => { setField(next); setStart(0); setMembers([]) }} />
    {field === '' ? null : <>
      <p>{members.length} selected out of {options.length}</p>
      {options.slice(start, start + size).map((member) => <Tick key={key(member)} says={member === null ? '(blank)' : JSON.stringify(member)} on={selected.has(key(member))} onTurn={(on) => { setMembers(on ? [...members, member] : members.filter((v) => key(v) !== key(member))) }} />)}
      {start === 0 ? null : <Press says="Previous members" onPress={() => { setStart(start - size) }} />}
      {start + size >= options.length ? null : <Press says="Next members" onPress={() => { setStart(start + size) }} />}
    </>}
    <Chosen says="Date field" options={fields} value={date} onChoose={(next) => { setDate(next); setFrom(undefined); setThrough(undefined) }} />
    {date === '' ? null : <>
      <Entry says="From date" hint="YYYY-MM-DD" value={first} onChange={setFrom} />
      {days.length < 2 ? null : <input type="range" aria-label="First included date" aria-valuetext={first} min={0} max={days.length - 1} value={startDay < 0 ? days.length - 1 : startDay} onChange={(event) => {
        const next = days[event.currentTarget.valueAsNumber]
        if (next === undefined) return
        setFrom(next)
        if (last < next) setThrough(next)
      }} />}
      <Entry says="Through date" hint="YYYY-MM-DD" value={last} onChange={setThrough} />
      {days.length < 2 ? null : <input type="range" aria-label="Last included date" aria-valuetext={last} min={0} max={days.length - 1} value={Math.max(0, days.findLastIndex((d) => d <= last))} onChange={(event) => {
        const next = days[event.currentTarget.valueAsNumber]
        if (next === undefined) return
        setThrough(next)
        if (first > next) setFrom(next)
      }} />}
    </>}
    </> : <p>Change the member selection and date range at {owner}</p>}
    <Press says="Apply analysis" off={off} onPress={apply} />
  </details>
}
