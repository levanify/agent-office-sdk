import { isRefusal } from '@office/core'
import { rowsBehind, type PivotPage } from '../read/pivot-rows.ts'
import { placeOfRows } from '../model/place.ts'
import { areaIn } from '../model/boxes.ts'
import { rangeSource } from '../model/pivot-source.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readSpot, writeBox } from '../model/address.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { pivotsOn, type PivotInfo } from '../model/pivot-status.ts'
import { type Table } from '../model/sheet-parts.ts'
import { aggregations, dateGroups, pivotOrders } from '../model/pivot-parts.ts'
import { withSheet } from './command-edits.ts'
import { Jump, useEditAsOpened, type Open } from './panel-fields.tsx'
import { incompleteFilter, PivotMembers, type MemberFilter } from './pivot-members.tsx'
import { PivotAnalysis } from './pivot-analysis.tsx'
import { setPivot } from './raw-edits.ts'

const periods = {
  none: 'Original values',
  month: 'Month',
  quarter: 'Quarter',
  year: 'Year',
  monthOfYear: 'Month, all years together',
} as const
const ordering = { label: 'Label', largest: 'Largest subtotal first', smallest: 'Smallest subtotal first' } as const
const words = {
  sum: 'Sum',
  count: 'Count filled cells',
  min: 'Minimum',
  max: 'Maximum',
  average: 'Average',
  countNumbers: 'Count numbers',
} as const
const noColumns = 'none'
function Fields({
  view,
  table,
  initialPivot,
}: Open & { readonly table: Table; readonly initialPivot?: PivotInfo }): ReactNode {
  const edit = useEditAsOpened(view)
  const fields = table.columns.map((c) => ({ value: String(c.column), says: c.name }))
  const current = (name: string | undefined, start: number) =>
    (initialPivot === undefined ? fields[start] : fields.find((field) => field.says === name))?.value ?? ''
  const [row, setRow] = useState(() => current(initialPivot?.rows, 0)),
    [column, setColumn] = useState(() =>
      initialPivot !== undefined && initialPivot.columns === undefined ? noColumns : current(initialPivot?.columns, 1),
    )
  const [amount, setAmount] = useState(() => current(initialPivot?.values, fields.length > 2 ? 2 : 0))
  const [filter, setFilter] = useState<MemberFilter>({ field: '', members: [] })
  const [rowDates, setRowDates] = useState<(typeof dateGroups)[number]>(initialPivot?.rowDates ?? 'none'),
    [columnDates, setColumnDates] = useState<(typeof dateGroups)[number]>(initialPivot?.columnDates ?? 'none')
  const [rowOrder, setRowOrder] = useState<(typeof pivotOrders)[number]>(initialPivot?.rowOrder ?? 'label')
  const [aggregate, setAggregate] = useState<(typeof aggregations)[number]>(initialPivot?.aggregate ?? 'sum')
  const [at, setAt] = useState(() => {
    const { row, column } = view.state.choice.active
    return initialPivot?.at ?? writeBox({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
  })
  const name = (value: string): string | undefined => fields.find((f) => f.value === value)?.says
  const incomplete = [row, amount, ...(column === noColumns ? [] : [column])].some((key) => name(key) === undefined)
  const swap = (): void => {
    if (column === noColumns) return
    setRow(column)
    setColumn(row)
    setRowDates(columnDates)
    setColumnDates(rowDates)
  }
  const place = (axis: 'Rows' | 'Columns' | 'Values', value: string): void => {
    if (axis === 'Columns' && value === noColumns) {
      setColumn(noColumns)
      setColumnDates('none')
      return
    }
    if (name(value) === undefined) return
    if (axis === 'Values') {
      setAmount(value)
      return
    }
    if (value === (axis === 'Rows' ? column : row)) {
      swap()
      return
    }
    if (axis === 'Rows') {
      setRow(value)
      setRowDates('none')
    } else {
      setColumn(value)
      setColumnDates('none')
    }
  }
  const drop = (axis: 'Rows' | 'Columns' | 'Values' | 'Filters', children: ReactNode) => (
    <div
      role="group"
      aria-label={axis}
      onDragOver={(event) => {
        event.preventDefault()
      }}
      onDrop={(event) => {
        event.preventDefault()
        const value = event.dataTransfer.getData('application/x-office-pivot-' + table.id)
        if (axis !== 'Filters') {
          place(axis, value)
          return
        }
        const field = name(value)
        if (field !== undefined && field !== filter.field) setFilter({ field, members: [] })
      }}
    >
      {children}
    </div>
  )
  const target = (axis: 'Rows' | 'Columns' | 'Values', says: string, value: string) =>
    drop(
      axis,
      <Chosen
        says={says}
        options={[
          ...(name(value) === undefined && value !== noColumns ? [{ value: '', says: 'Choose a replacement' }] : []),
          ...(axis === 'Columns' ? [{ value: noColumns, says: 'No columns' }] : []),
          ...fields,
        ]}
        value={name(value) === undefined && value !== noColumns ? '' : value}
        onChoose={(key) => {
          place(axis, key)
        }}
      />,
    )
  const apply = (): void => {
    const destination = withSheet(view, at),
      where =
        initialPivot === undefined
          ? { at: destination }
          : { at: initialPivot.at, ...(destination === initialPivot.at ? {} : { moveTo: destination }) }
    edit(
      [
        setPivot({
          ...where,
          source: table.name,
          ...(initialPivot?.moreRows !== undefined && name(row) === initialPivot.rows ? {} : { rows: name(row) }),
          columns: column === noColumns ? null : name(column),
          ...(initialPivot !== undefined && name(amount) === initialPivot.values ? {} : { values: name(amount) }),
          aggregate,
          rowDates,
          columnDates,
          rowOrder,
          ...(filter.field === '' ? {} : { filter }),
        }),
      ],
      initialPivot === undefined ? 'Create pivot' : 'Update pivot',
    )
  }
  return (
    <div
      role="group"
      aria-label={initialPivot === undefined ? 'New pivot' : 'Edit ' + initialPivot.at}
      className="ao-stack"
    >
      <p className="ao-quiet">Drag a field to a selector or choose it from the list.</p>
      <div className="ao-panel-buttons">
        {fields.map((field) => (
          <span
            className="ao-pivot-field"
            draggable
            key={field.value}
            onDragStart={(event) => {
              event.dataTransfer.setData('application/x-office-pivot-' + table.id, field.value)
            }}
          >
            {field.says}
          </span>
        ))}
      </div>
      {incomplete ? <p role="status">Replace the missing fields before updating the pivot.</p> : null}
      {target('Rows', 'Row field', row)}
      {target('Columns', 'Column field', column)}
      <Press says="Swap rows and columns" onPress={swap} />
      {target('Values', 'Value field', amount)}
      {initialPivot === undefined
        ? drop(
            'Filters',
            <PivotMembers retained={[]} view={view} table={table} selection={filter} onChange={setFilter} />,
          )
        : null}
      <Chosen
        says="Summarize by"
        options={aggregations.map((value) => ({ value, says: words[value] }))}
        value={aggregate}
        onChoose={setAggregate}
      />
      <Chosen
        says="Group row dates"
        options={dateGroups.map((value) => ({ value, says: periods[value] }))}
        value={rowDates}
        onChoose={setRowDates}
      />
      <Chosen
        says="Group column dates"
        options={dateGroups.map((value) => ({ value, says: periods[value] }))}
        value={columnDates}
        onChoose={setColumnDates}
      />
      <Chosen
        says="Order rows by"
        options={pivotOrders.map((value) => ({ value, says: ordering[value] }))}
        value={rowOrder}
        onChoose={setRowOrder}
      />
      <Entry says="Top left cell" value={at} onChange={setAt} />
      <Press
        says={initialPivot === undefined ? 'Create pivot' : 'Update pivot'}
        look="main"
        off={incomplete || incompleteFilter(filter) || row === column || at.trim() === ''}
        onPress={apply}
      />
    </div>
  )
}

function SourceRows({ view }: Open): ReactNode {
  const [cell, setCell] = useState(''),
    [page, setPage] = useState<PivotPage>({})
  const data = useRead(view.host, ({ reader, version }) =>
    cell === '' ? undefined : rowsBehind(reader, version, withSheet(view, cell), { ...page, limit: 10 }),
  )
  const next = data === undefined || isRefusal(data) ? undefined : data.next
  return (
    <>
      <Press
        says="Trace selected result"
        onPress={() => {
          const { row, column } = view.state.choice.active
          setCell(withSheet(view, writeBox({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })))
          setPage({})
        }}
      />
      <Entry
        says="Trace pivot result"
        value={cell}
        onChange={(at) => {
          setCell(at.trim())
          setPage({})
        }}
      />
      {data === undefined ? null : isRefusal(data) ? (
        <p>{data.message}</p>
      ) : (
        <>
          <p>{data.total} source rows</p>
          {data.rows.map(({ sheet, row, place, column, position }) => (
            <Jump
              key={row}
              view={view}
              sheet={sheet}
              at={{ row: position, column }}
              says="Source"
              here={place}
              shown={placeOfRows(sheet, row)}
            />
          ))}
          {next === undefined ? null : (
            <Press
              says="Next rows"
              onPress={() => {
                setPage({ after: next })
              }}
            />
          )}
        </>
      )}
      {page.after === undefined ? null : (
        <Press
          says="First rows"
          onPress={() => {
            setPage({})
          }}
        />
      )}
    </>
  )
}

function fromRange(reader: WorkbookReader, address: string) {
  const spot = readSpot(address)
  if (spot?.whole !== 'cells' || spot.sheet === undefined || spot.box === undefined) return undefined
  const sheet = reader.sheetNamed(spot.sheet)
  if (sheet?.visibility !== 'visible') return undefined
  const area = areaIn(sheet, spot.box)
  return area === undefined ? undefined : rangeSource(sheet, area)
}

export function PivotPanel({ view }: Open): ReactNode {
  const [source, setSource] = useState(''),
    [range, setRange] = useState('')
  const allowed = usePart(view.followers, 'state', () => view.canEdit && view.can('setPivot'))
  const { tables, pivots, selected, ranges } = useRead(view.host, ({ reader }) => {
    const sheets = reader.sheets.filter((sheet) => sheet.visibility === 'visible')
    const tables = sheets.flatMap((sheet) => sheet.parts.tables)
    const pivots = sheets.flatMap((sheet) => pivotsOn(reader, sheet))
    const ranges = new Map(
      pivots.flatMap(({ source }) =>
        source?.includes('!') === true ? [[source, fromRange(reader, source)] as const] : [],
      ),
    )
    return {
      tables,
      pivots,
      ranges,
      selected: range.trim() === '' ? undefined : fromRange(reader, withSheet(view, range)),
    }
  })
  const useRange = tables.length === 0 || source === 'range'
  const table = useRange ? selected : (tables.find((t) => t.id === source) ?? tables[0])
  if (!allowed) return null
  return (
    <Part title="Pivot tables">
      {pivots.map((pivot) => {
        const { at, source: name, aggregate, state, nativeProblem } = pivot,
          sourceTable = name === undefined ? undefined : (ranges.get(name) ?? tables.find((t) => t.name === name))
        return (
          <div key={at}>
            <p>
              {name ?? 'Missing source'} · {words[aggregate]} · {at}
            </p>
            <p role="status">
              {state === 'current'
                ? (nativeProblem ?? 'Pivot is current')
                : state === 'stale'
                  ? 'Source changed. Refresh this pivot.'
                  : 'Check the source and fields before refreshing.'}
            </p>
            {sourceTable === undefined ? null : (
              <details>
                <summary>Change fields or move</summary>
                <Fields key={JSON.stringify(pivot)} view={view} table={sourceTable} initialPivot={pivot} />
              </details>
            )}
            {sourceTable === undefined ? null : (
              <PivotAnalysis
                key={JSON.stringify(pivot)}
                view={view}
                initialPivot={pivot}
                table={sourceTable}
                related={pivots.filter((p) => p.source === name)}
              />
            )}
            <div className="ao-panel-buttons">
              <Press
                says="Refresh pivot"
                off={name === undefined}
                onPress={() => {
                  view.edit([setPivot({ at })], 'Refresh pivot')
                }}
              />
              <Press
                says="Remove pivot"
                onPress={() => {
                  view.edit([setPivot({ at, remove: true })], 'Remove pivot')
                }}
              />
            </div>
          </div>
        )
      })}
      {pivots.length === 0 ? null : <SourceRows view={view} />}
      {tables.length === 0 ? null : (
        <Chosen
          says="Pivot source"
          options={[
            ...tables.map((t) => ({ value: String(t.id), says: t.name })),
            { value: 'range', says: 'Cell range' },
          ]}
          value={useRange ? 'range' : String(table?.id)}
          onChoose={setSource}
        />
      )}
      {useRange ? <Entry says="Source range" hint="A1:C20" value={range} onChange={setRange} /> : null}
      {table === undefined ? (
        <p className="ao-quiet">
          Include a row of text headings and at least one data row. Limit the range to 500,000 cells.
        </p>
      ) : (
        <Fields key={table.id} view={view} table={table} />
      )}
      <p>Refresh after changing the source. Numbers-only copies keep the displayed values.</p>
    </Part>
  )
}
