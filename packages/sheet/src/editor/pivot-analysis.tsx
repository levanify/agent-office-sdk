import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { calendarOf } from '@office/draw'
import { Chosen, Entry, Press, Tick, useRead } from '@office/draw/editor'
import { periodOf, calendarDate } from '../changing/pivot-window.ts'
import { addressOfDrawing } from '../model/drawing-place.ts'
import { measureTitles } from '../model/pivot-measures.ts'
import type { PivotInfo } from '../model/pivot-status.ts'
import { type Table } from '../model/sheet-parts.ts'
import { pivotDisplays, type TimelineUnit, timelineUnits } from '../model/pivot-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { incompleteFilter, optionsIn, PivotMembers, type MemberFilter } from './pivot-members.tsx'
import { setPivot } from './raw-edits.ts'

function dateOptions(book: WorkbookReader, table: Table, field: string, unit: TimelineUnit) {
  if (field === '') return []
  const dates = new Set<string>()
  for (const value of optionsIn(book, table, field, [])) {
    if (value === null) continue
    if (typeof value !== 'number' || value < 0 || value >= 2_958_466) return []
    const { year, month, day } = calendarOf(value, book.calculation.date1904)
    if (year > 9999 || day < 1 || (year === 1900 && month === 2 && day === 29)) return []
    dates.add(`${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`)
  }
  const periods: { readonly from: string; readonly through: string }[] = []
  for (const date of [...dates].sort()) {
    if ((periods.at(-1)?.through ?? '') < date) periods.push(periodOf(date, unit))
  }
  return periods
}

export function PivotAnalysis({
  view,
  table,
  initialPivot,
  related,
}: Open & {
  readonly table: Table
  readonly initialPivot: PivotInfo
  readonly related: readonly PivotInfo[]
}): ReactNode {
  const edit = useEditAsOpened(view)
  const [selection, setSelection] = useState<MemberFilter>({
    field: initialPivot.filter?.field ?? '',
    members: initialPivot.filter?.members ?? [],
  })
  const [date, setDate] = useState(initialPivot.dateWindow?.field ?? ''),
    [from, setFrom] = useState<string | undefined>(initialPivot.dateWindow?.from),
    [through, setThrough] = useState<string | undefined>(initialPivot.dateWindow?.through)
  const [granularity, setUnit] = useState(initialPivot.dateWindow?.granularity)
  const unit = granularity ?? 'day'
  const periods = useRead(view.host, ({ reader }) => dateOptions(reader, table, date, unit))
  const first = from ?? periods[0]?.from ?? '',
    last = through ?? periods.at(-1)?.through ?? ''
  const valid =
    Result.isSuccess(readAs(calendarDate, first)) && Result.isSuccess(readAs(calendarDate, last)) && first <= last
  const startPeriod = periods.findIndex((d) => d.through >= first)
  const changeUnit = (next: TimelineUnit) => {
    setUnit(next)
    if (valid) {
      setFrom(periodOf(first, next).from)
      setThrough(periodOf(last, next).through)
    }
  }
  const [showAs, setDisplay] = useState(initialPivot.showAs ?? 'value'),
    [owner, setOwner] = useState(initialPivot.filtersFrom ?? '')
  const [chart, setChart] = useState(initialPivot.chart ?? '')
  const charts = useRead(view.host, ({ reader }) =>
    reader.sheets
      .filter((sheet) => sheet.visibility === 'visible')
      .flatMap((sheet) =>
        sheet.parts.drawings
          .filter((drawing) => drawing.kind === 'chart')
          .map((drawing) => addressOfDrawing(reader, drawing.id) ?? drawing.id),
      ),
  )
  const [calculate, setCalculate] = useState(initialPivot.expression !== undefined)
  const [formula, setFormula] = useState(initialPivot.expression?.formula ?? ''),
    [name, setName] = useState(initialPivot.expression?.name ?? '')
  const [scope, setScope] = useState(initialPivot.expression?.scope ?? 'group')
  const fields = [{ value: '', says: 'All' }, ...table.columns.map((c) => ({ value: c.name, says: c.name }))]
  const controls = related.filter((p) => p.filtersFrom === initialPivot.at)
  const choices = related.filter((p) => p.at !== initialPivot.at && p.filtersFrom === undefined)
  const off =
    (calculate && (name.trim() === '' || formula.trim() === '')) ||
    (owner === '' && (incompleteFilter(selection) || (date !== '' && !valid)))
  const apply = (): void => {
    const filter = selection.field === '' ? null : selection,
      dateWindow =
        date === ''
          ? null
          : { field: date, from: first, through: last, ...(granularity === undefined ? {} : { granularity }) }
    const settings = owner === '' ? { filter, dateWindow, filtersFrom: null } : { filtersFrom: owner }
    const expression = calculate ? { name, scope, formula } : null
    edit(
      [setPivot({ at: initialPivot.at, showAs, expression, chart: chart === '' ? null : chart, ...settings })],
      'Update pivot analysis',
    )
  }
  return (
    <details>
      <summary>Analyze {initialPivot.at}</summary>
      {charts.length === 0 && chart === '' ? null : (
        <>
          <Chosen
            says="Linked chart"
            value={chart}
            options={[{ value: '', says: 'None' }, ...charts.map((value) => ({ value, says: value }))]}
            onChoose={setChart}
          />
          {chart === '' ? null : <p>The chart will use the filtered rows and columns, excluding grand totals.</p>}
        </>
      )}
      <Tick says="Calculated measure" on={calculate} onTurn={setCalculate} />
      {calculate ? (
        <>
          <Entry says="Calculation name" value={name} onChange={setName} />
          <Entry says="Measure formula" hint="([Sales]-[Cost])/[Sales]" value={formula} onChange={setFormula} />
          <Chosen
            says="Calculate"
            value={scope}
            onChoose={setScope}
            options={[
              { value: 'group', says: 'On each subtotal' },
              { value: 'row', says: 'On each source row' },
            ]}
          />
          <p>Use column headings in brackets, numbers, parentheses and + − * /.</p>
        </>
      ) : null}
      <Chosen
        says="Show values as"
        value={showAs}
        onChoose={setDisplay}
        options={pivotDisplays.map((value) => ({ value, says: measureTitles[value] }))}
      />
      {controls.length > 0 ? (
        <p>Filters also apply to {controls.map((p) => p.at).join(', ')}</p>
      ) : choices.length === 0 && owner === '' ? null : (
        <Chosen
          says="Use filters from"
          options={[{ value: '', says: 'This pivot' }, ...choices.map((p) => ({ value: p.at, says: p.at }))]}
          value={owner}
          onChoose={setOwner}
        />
      )}
      {owner === '' ? (
        <>
          <PivotMembers
            view={view}
            table={table}
            selection={selection}
            onChange={setSelection}
            retained={initialPivot.filter?.field === selection.field ? initialPivot.filter.members : []}
          />
          <Chosen
            says="Date field"
            options={fields}
            value={date}
            onChoose={(next) => {
              setDate(next)
              setFrom(undefined)
              setThrough(undefined)
            }}
          />
          {date === '' ? null : (
            <>
              <Chosen
                says="Timeline unit"
                value={unit}
                options={timelineUnits.map((value) => ({
                  value,
                  says: value.charAt(0).toUpperCase() + value.slice(1),
                }))}
                onChoose={changeUnit}
              />
              {unit === 'day' ? null : <p>Include the entire first and last {unit}.</p>}
              <Entry says="From date" hint="YYYY-MM-DD" value={first} onChange={setFrom} />
              {periods.length < 2 ? null : (
                <input
                  type="range"
                  aria-label="First included date"
                  aria-valuetext={first}
                  min={0}
                  max={periods.length - 1}
                  value={startPeriod < 0 ? periods.length - 1 : startPeriod}
                  onChange={(event) => {
                    const next = periods[event.currentTarget.valueAsNumber]
                    if (next === undefined) return
                    setFrom(next.from)
                    if (last < next.from) setThrough(next.through)
                  }}
                />
              )}
              <Entry says="Through date" hint="YYYY-MM-DD" value={last} onChange={setThrough} />
              {periods.length < 2 ? null : (
                <input
                  type="range"
                  aria-label="Last included date"
                  aria-valuetext={last}
                  min={0}
                  max={periods.length - 1}
                  value={Math.max(
                    0,
                    periods.findLastIndex((d) => d.from <= last),
                  )}
                  onChange={(event) => {
                    const next = periods[event.currentTarget.valueAsNumber]
                    if (next === undefined) return
                    setThrough(next.through)
                    if (first > next.through) setFrom(next.from)
                  }}
                />
              )}
            </>
          )}
        </>
      ) : (
        <p>Change the member selection and date range at {owner}</p>
      )}
      <Press says="Apply analysis" off={off} onPress={apply} />
    </details>
  )
}
