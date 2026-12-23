import { useState, type ReactNode } from 'react'
import { Chosen, Empty, Entry, IconPress, Part, Press, Tick, usePart, useRead, Written } from '@office/draw/editor'
import { writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Table } from '../model/sheet-parts.ts'
import { totalKinds } from '../changing/table-shape.ts'
import { CellsEntry, chosenCells } from './cells-entry.tsx'
import { dataBox, hasHeadings, withSheet } from './command-edits.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { ScenarioPanel } from './scenario-panel.tsx'
import { PivotPanel } from './pivot-panel.tsx'
import { removeTable, setTable } from './raw-edits.ts'
import { isInside, isOneCell } from './states/choosing.ts'

const totalNames: Readonly<Record<(typeof totalKinds)[number], string>> = {
  none: 'Nothing',
  sum: 'Sum',
  average: 'Average',
  count: 'How many are filled',
  countNums: 'How many numbers',
  min: 'Smallest',
  max: 'Largest',
  stdDev: 'Standard deviation',
  var: 'Variance',
}
const looksNamed = (): readonly { readonly value: string; readonly says: string }[] =>
  [
    ['', 'None'],
    ...(['Light', 'Medium', 'Dark'] as const).flatMap((shade) =>
      Array.from(
        { length: shade === 'Light' ? 21 : shade === 'Medium' ? 28 : 11 },
        (_, i) => [`TableStyle${shade}${i + 1}`, `${shade} ${i + 1}`] as const,
      ),
    ),
  ].flatMap(([value = '', says = '']) => ({ value, says }))
function NewTable({ view, onDone }: Open & { readonly onDone: () => void }): ReactNode {
  const edit = useEditAsOpened(view)
  const [cells, setCells] = useState(() =>
      isOneCell(view.state.choice) ? writeBox(dataBox(view)) : chosenCells(view),
    ),
    [headings, setHeadings] = useState(() => hasHeadings(view, dataBox(view))),
    [name, setName] = useState('')
  const go = (): void => {
    if (
      edit(
        [setTable({ range: withSheet(view, cells), headings, ...(name.trim() === '' ? {} : { name: name.trim() }) })],
        'Make a table',
      )
    )
      onDone()
  }
  return (
    <Part title="New table">
      <CellsEntry view={view} says="Cells" value={cells} onChange={setCells} />
      <Tick says="The first row holds headings" on={headings} onTurn={setHeadings} />
      <Entry says="Name" value={name} hint="We find one" onChange={setName} />
      <div className="ao-panel-buttons">
        <Press says="Cancel" look="plain" onPress={onDone} />
        <Press says="Make it" look="main" off={cells.trim() === ''} onPress={go} />
      </div>
    </Part>
  )
}
function OneTable({
  view,
  table,
  cells,
  off,
}: Open & { readonly table: Table; readonly cells: string; readonly off: boolean }): ReactNode {
  const set = (to: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setTable({ table: table.name, ...to })], says)
    },
    looks = looksNamed(),
    style = looks.find((l) => l.value === (table.look ?? ''))
  const totalOf = (c: Table['columns'][number]): (typeof totalKinds)[number] | 'own' =>
    c.totalFormula !== undefined || (c.total !== undefined && !totalKinds.some((k) => k === c.total))
      ? 'own'
      : (totalKinds.find((k) => k === c.total) ?? 'none')
  return (
    <>
      <Part title="This table">
        <Written
          says="Name in formulas"
          value={table.name}
          off={off}
          onDone={(name) => {
            if (name.trim() !== '') set({ name: name.trim() }, 'Name a table')
          }}
        />
        <Written
          says="Cells, without the total row"
          value={cells}
          off={off}
          onDone={(range) => {
            if (range.trim() !== '') set({ range: withSheet(view, range) }, 'Change the cells of a table')
          }}
        />
        <Tick
          says="Filter buttons"
          on={table.filter !== undefined}
          off={off}
          onTurn={(filter) => {
            set({ filter }, 'Filter buttons')
          }}
        />
      </Part>
      <Part title="Total row">
        <Tick
          says="Show a total row"
          on={table.totals}
          off={off}
          onTurn={(on) => {
            set({ totals: on ? {} : false }, on ? 'Add a total row' : 'Remove the total row')
          }}
        />
        {table.totals
          ? table.columns.map((c) => {
              const kind = totalOf(c)
              return (
                <Chosen
                  key={c.column}
                  says={c.name}
                  value={kind}
                  options={[
                    ...(kind === 'own' ? [{ value: 'own' as const, says: 'Its own words or formula' }] : []),
                    ...totalKinds.map((k) => ({ value: k, says: totalNames[k] })),
                  ]}
                  off={off}
                  onChoose={(next) => {
                    if (next !== 'own') set({ totals: { [c.name]: next } }, `Total of ${c.name}`)
                  }}
                />
              )
            })
          : null}
      </Part>
      <Part title="Look">
        <Chosen
          says="Style"
          value={style?.value ?? 'own'}
          options={style === undefined ? [{ value: 'own', says: table.look ?? 'Own style' }, ...looks] : looks}
          off={off}
          onChoose={(next) => {
            if (next !== 'own') set({ style: next }, 'Style of a table')
          }}
        />
        <div className="ao-look-ticks">
          <Tick
            says="Striped rows"
            on={table.rowStripes}
            off={off}
            onTurn={(bandedRows) => {
              set({ bandedRows }, 'Striped rows')
            }}
          />
          <Tick
            says="Striped columns"
            on={table.columnStripes}
            off={off}
            onTurn={(bandedColumns) => {
              set({ bandedColumns }, 'Striped columns')
            }}
          />
          <Tick
            says="First column"
            on={table.firstColumn}
            off={off}
            onTurn={(firstColumn) => {
              set({ firstColumn }, 'First column')
            }}
          />
          <Tick
            says="Last column"
            on={table.lastColumn}
            off={off}
            onTurn={(lastColumn) => {
              set({ lastColumn }, 'Last column')
            }}
          />
        </div>
      </Part>
      <div className="ao-panel-part">
        <Press
          says="Turn it back into plain cells"
          look="plain"
          off={off}
          onPress={() => {
            view.edit([removeTable(table.name)], 'Turn a table into plain cells')
          }}
        />
      </div>
    </>
  )
}
export function TablesPanel({ view }: Open): ReactNode {
  const tablesEnabled = usePart(view.followers, 'state', () => view.can('setTable'))
  const off = !usePart(view.followers, 'state', () => view.canEdit),
    {
      sheet: on,
      choice: { active },
    } = usePart(view.followers, 'state', () => view.look),
    [making, setMaking] = useState(false)
  const tables = useRead(view.host, ({ reader }) =>
      reader.sheets
        .filter((s) => s.visibility === 'visible' || s.id === on)
        .flatMap((sheet) =>
          sheet.parts.tables.map((table) => {
            const box = boxIn(sheet, table.area)
            return {
              table,
              box,
              sheet: sheet.id,
              sheetName: sheet.name,
              cells: box === undefined ? '' : writeBox(table.totals ? { ...box, toRow: box.toRow - 1 } : box),
            }
          }),
        ),
    ),
    here = tables.find((t) => t.sheet === on && t.box !== undefined && isInside(t.box, active))
  return (
    <>
      {!tablesEnabled ? null : making ? (
        <NewTable
          view={view}
          onDone={() => {
            setMaking(false)
          }}
        />
      ) : here === undefined ? (
        <div className="ao-panel-part">
          <Press
            says="Make a table of these cells"
            look="plain"
            off={off}
            onPress={() => {
              setMaking(true)
            }}
          />
        </div>
      ) : (
        <OneTable key={here.table.id} view={view} table={here.table} cells={here.cells} off={off} />
      )}
      <PivotPanel view={view} />
      <ScenarioPanel key={on} view={view} />
      {!tablesEnabled ? null : tables.length === 0 ? (
        <Empty>No tables yet. A table grows as you type below it, and formulas can use its headings</Empty>
      ) : (
        <Part title="In this file">
          <ul className="ao-list">
            {tables.map(({ table, box, sheet, sheetName, cells }) => (
              <li key={table.id} className="ao-listed">
                <button
                  type="button"
                  className="ao-jump"
                  disabled={box === undefined}
                  onClick={() => {
                    if (box !== undefined)
                      view.goTo(sheet, {
                        from: { row: box.fromRow, column: box.fromColumn },
                        to: { row: box.toRow, column: box.toColumn },
                        whole: 'cells',
                      })
                  }}
                >
                  <b>{table.name}</b>
                  <span>
                    {sheetName} {cells}
                  </span>
                </button>
                <IconPress
                  says={`Turn ${table.name} into plain cells`}
                  icon="bin"
                  off={off}
                  onPress={() => {
                    view.edit([removeTable(table.name)], 'Turn a table into plain cells')
                  }}
                />
              </li>
            ))}
          </ul>
        </Part>
      )}
    </>
  )
}
