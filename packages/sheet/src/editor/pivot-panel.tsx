import { isRefusal } from '@office/core'
import { rowsBehind, type PivotPage } from '../read/pivot-rows.ts'
import { writeBox } from '../model/address.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { pivotsOn } from '../model/pivot-status.ts'
import { aggregations, dateGroups, pivotOrders, type Table } from '../model/sheet-parts.ts'
import { withSheet } from './command-edits.ts'
import { Jump, useEditAsOpened, type Open } from './panel-fields.tsx'
import { PivotAnalysis } from './pivot-analysis.tsx'
import { setPivot } from './raw-edits.ts'

const periods = { none: 'Original values', month: 'Month', quarter: 'Quarter', year: 'Year' } as const
const ordering = { label: 'Label', largest: 'Largest subtotal first', smallest: 'Smallest subtotal first' } as const
const words = { sum: 'Sum', count: 'Count filled cells', min: 'Minimum', max: 'Maximum', average: 'Average' } as const
function Fields({ view, table }: Open & { readonly table: Table }): ReactNode {
  const edit = useEditAsOpened(view)
  const fields = table.columns.map((c) => ({ value: String(c.column), says: c.name }))
  const [row, setRow] = useState(fields[0]?.value ?? ''), [column, setColumn] = useState(fields[1]?.value ?? ''), [amount, setAmount] = useState(fields[2]?.value ?? fields[0]?.value ?? '')
  const [rowDates, setRowDates] = useState<(typeof dateGroups)[number]>('none'), [columnDates, setColumnDates] = useState<(typeof dateGroups)[number]>('none')
  const [rowOrder, setRowOrder] = useState<(typeof pivotOrders)[number]>('label')
  const [aggregate, setAggregate] = useState<(typeof aggregations)[number]>('sum')
  const [at, setAt] = useState(() => {
    const { row, column } = view.state.choice.active
    return writeBox({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
  })
  const name = (value: string): string | undefined => fields.find((f) => f.value === value)?.says
  const off = row === column || [row, column, amount].some((key) => name(key) === undefined) || at.trim() === ''
  return <>
    <Chosen says="Row field" options={fields} value={row} onChoose={setRow} />
    <Chosen says="Column field" options={fields} value={column} onChoose={setColumn} />
    <Chosen says="Value field" options={fields} value={amount} onChoose={setAmount} />
    <Chosen says="Summarize by" options={aggregations.map((value) => ({ value, says: words[value] }))} value={aggregate} onChoose={setAggregate} />
    <Chosen says="Group row dates" options={dateGroups.map((value) => ({ value, says: periods[value] }))} value={rowDates} onChoose={setRowDates} />
    <Chosen says="Group column dates" options={dateGroups.map((value) => ({ value, says: periods[value] }))} value={columnDates} onChoose={setColumnDates} />
    <Chosen says="Order rows by" options={pivotOrders.map((value) => ({ value, says: ordering[value] }))} value={rowOrder} onChoose={setRowOrder} />
    <Entry says="Top left cell" value={at} onChange={setAt} />
    <Press says="Create pivot" look="main" off={off} onPress={() => { edit([setPivot({ at: withSheet(view, at), source: table.name, rows: name(row), columns: name(column), values: name(amount), aggregate, rowDates, columnDates, rowOrder })], 'Create pivot') }} />
  </>
}

function SourceRows({ view }: Open): ReactNode {
  const [cell, setCell] = useState(''), [page, setPage] = useState<PivotPage>({})
  const data = useRead(view.host, ({ reader, version }) => cell === '' ? undefined : rowsBehind(reader, version, withSheet(view, cell), { ...page, limit: 10 }))
  const next = data === undefined || isRefusal(data) ? undefined : data.next
  return <>
    <Entry says="Trace pivot result" value={cell} onChange={(at) => { setCell(at.trim()); setPage({}) }} />
    {data === undefined ? null : isRefusal(data) ? <p>{data.message}</p> : <>
      <p>{data.total} source rows</p>
      {data.rows.map(({ sheet, row, place, column, position }) => <Jump key={row} view={view} sheet={sheet} at={{ row: position, column }} says="Source" here={place} />)}
      {next === undefined ? null : <Press says="Next rows" onPress={() => { setPage({ after: next }) }} />}
    </>}
    {page.after === undefined ? null : <Press says="First rows" onPress={() => { setPage({}) }} />}
  </>
}

export function PivotPanel({ view }: Open): ReactNode {
  const [source, setSource] = useState('')
  const allowed = usePart(view.followers, 'state', () => view.canEdit && view.can('setPivot'))
  const { tables, pivots } = useRead(view.host, ({ reader }) => {
    const sheets = reader.sheets.filter((sheet) => sheet.visibility === 'visible')
    const tables = sheets.flatMap((sheet) => sheet.parts.tables)
    const pivots = sheets.flatMap((sheet) => pivotsOn(reader, sheet))
    return { tables, pivots }
  })
  const table = tables.find((t) => t.id === source) ?? tables[0]
  if (!allowed || table === undefined && pivots.length === 0) return null
  return <Part title="Pivot tables">
    {pivots.map((pivot) => {
      const { at, source: name, aggregate, state, nativeProblem } = pivot, sourceTable = tables.find((t) => t.name === name)
      return <div key={at}>
      <p>{name ?? 'Missing source'} · {words[aggregate]} · {at}</p>
      <p role="status">{state === 'current' ? nativeProblem ?? 'Pivot is current' : state === 'stale' ? 'Source changed. Refresh this pivot.' : 'Check the source and fields before refreshing.'}</p>
      {sourceTable === undefined ? null : <PivotAnalysis key={JSON.stringify(pivot)} view={view} initialPivot={pivot} table={sourceTable} related={pivots.filter((p) => p.source === name)} />}
      <div className="ao-panel-buttons">
        <Press says="Refresh pivot" off={name === undefined} onPress={() => { view.edit([setPivot({ at })], 'Refresh pivot') }} />
        <Press says="Remove pivot" onPress={() => { view.edit([setPivot({ at, remove: true })], 'Remove pivot') }} />
      </div>
    </div>
    })}
    {pivots.length === 0 ? null : <SourceRows view={view} />}
    {table === undefined ? null : <>
      <Chosen says="Source table" options={tables.map((t) => ({ value: String(t.id), says: t.name }))} value={String(table.id)} onChoose={setSource} />
      <Fields key={table.id} view={view} table={table} />
    </>}
    <p>Refresh after changing the source. Numbers-only copies keep the displayed values.</p>
  </Part>
}
