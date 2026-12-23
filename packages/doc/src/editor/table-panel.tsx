import type { ReactNode } from 'react'
import { Colours, Press, usePart, useRead } from '@office/draw/editor'
import { merge } from './command-edits.ts'
import { Amount, Chosen, Empty, Part, Tick, type Open } from './panel-fields.tsx'
import { setTableCells, setTableLayout } from './raw-edits.ts'
import { inkFor } from './style-names.ts'
import { TableFormula } from './table-formula.tsx'
import { SortRows } from './sort-rows.tsx'
import { tableFacts } from './table-facts.ts'

const sides = [
    { value: 'left', says: 'Left' },
    { value: 'centre', says: 'Centre' },
    { value: 'right', says: 'Right' },
  ] as const,
  uprights = [
    { value: 'top', says: 'Top' },
    { value: 'middle', says: 'Middle' },
    { value: 'bottom', says: 'Bottom' },
  ] as const
const sets = [
  {
    says: 'All',
    borders: { top: { width: 0.5 }, bottom: { width: 0.5 }, left: { width: 0.5 }, right: { width: 0.5 } },
  },
  { says: 'Above', borders: { top: { width: 0.5 } } },
  { says: 'Below', borders: { bottom: { width: 0.5 } } },
  { says: 'Left', borders: { left: { width: 0.5 } } },
  { says: 'Right', borders: { right: { width: 0.5 } } },
  { says: 'None', borders: { top: 'none', bottom: 'none', left: 'none', right: 'none' } },
] as const
export function TablePanel({ view }: Open): ReactNode {
  const { table, canEdit } = usePart(view.followers, 'state', () => view.lookShown),
    styles = usePart(view.followers, 'state', () => view.styles),
    facts = useRead(view.host, ({ reader }) => (table === undefined ? undefined : tableFacts(reader, table))),
    off = !canEdit
  if (table === undefined || facts === undefined) return <Empty>Put the caret in a table</Empty>
  const cells = (style: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setTableCells(table.table, table.address, { style })], says)
    },
    whole = (how: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setTableLayout(table.table, how)], says)
    }
  const sized = (count: number, from: number, to: number, value: number): readonly (number | null)[] =>
    Array.from({ length: count }, (_, i) => (i >= from && i <= to ? value : null))
  const move = (axis: 'row' | 'column', by: 1 | -1, says: string): ReactNode => {
    const from = axis === 'row' ? table.fromRow : table.fromColumn
    const end = axis === 'row' ? table.toRow : table.toColumn
    const size = axis === 'row' ? table.rows : table.columns
    return (
      <Press
        says={says}
        look="plain"
        off={off || from + by < 0 || end + by >= size}
        onPress={() => whole({ move: { axis, from: from + 1, count: end - from + 1, to: from + 1 + by } }, says)}
      />
    )
  }
  return (
    <>
      <Part title="Move">
        <div className="ao-pair">
          {move('row', -1, 'Move rows up')}
          {move('row', 1, 'Move rows down')}
        </div>
        <div className="ao-pair">
          {move('column', -1, 'Move columns left')}
          {move('column', 1, 'Move columns right')}
        </div>
      </Part>
      <Part title={table.many ? `Cells ${table.address}` : `Cell ${table.address}`}>
        {table.many || table.fromRow !== table.toRow || table.fromColumn !== table.toColumn ? (
          <Press
            says={table.many ? 'Merge selected cells' : 'Split merged cell'}
            look="plain"
            off={off}
            onPress={() => merge(view)}
          />
        ) : null}
        <div className="ao-row">
          <span>Background</span>
          <Colours
            says="Background of the cells"
            icon="fill"
            value={facts.fill}
            none="None"
            off={off}
            theme={styles.swatches}
            onChoose={(colour) => {
              cells({ fill: colour === null ? null : inkFor(styles, colour) }, 'Background of cells')
            }}
          />
        </div>
        <Chosen
          says="Text stands"
          value={facts.vertical}
          options={uprights}
          off={off}
          onChoose={(vertical) => {
            cells({ vertical }, 'Align cells')
          }}
        />
        <span className="ao-quiet">Lines</span>
        <div className="ao-sides">
          {sets.map(({ says, borders }) => (
            <Press
              key={says}
              says={says}
              look="plain"
              off={off}
              onPress={() => {
                cells({ borders }, 'Lines of cells')
              }}
            />
          ))}
        </div>
      </Part>
      <Part title="Size">
        <div className="ao-pair">
          <Amount
            says="Column width"
            value={facts.width}
            unit="pt"
            off={off}
            least={4}
            most={1584}
            onDone={(n) => {
              whole({ columnWidths: sized(table.columns, table.fromColumn, table.toColumn, n) }, 'Column width')
            }}
          />
          <Amount
            says="Least row height"
            value={facts.height}
            unit="pt"
            off={off}
            least={1}
            most={1584}
            onDone={(n) => {
              whole({ rowHeights: sized(table.rows, table.fromRow, table.toRow, n) }, 'Row height')
            }}
          />
        </div>
        <div className="ao-sides">
          <Press
            says="Columns of the same width"
            look="plain"
            off={off}
            onPress={() => {
              const each =
                Math.round((facts.widths.reduce((sum, w) => sum + w, 0) / Math.max(1, facts.widths.length)) * 10) / 10
              whole({ columnWidths: facts.widths.map(() => each) }, 'Columns of the same width')
            }}
          />
        </div>
      </Part>
      {canEdit && !table.many ? (
        <TableFormula
          key={[table.table, table.address, facts.expression].join('/')}
          view={view}
          table={table}
          initialExpression={facts.expression}
        />
      ) : null}
      <SortRows
        key={[table.table, table.columns, table.fromColumn, facts.headingRows, table.rows].join('/')}
        initialColumn={table.fromColumn + 1}
        columns={table.columns}
        rows={table.rows}
        initialHeadings={Math.max(facts.headingRows, facts.shows.some((f) => f.name === 'headingRow' && f.on) ? 1 : 0)}
        off={off}
        apply={(sort) => whole({ sort }, 'Sort table rows')}
      />
      <Part title="Whole table">
        {styles.tables.length === 0 ? null : (
          <Chosen
            says="Style"
            value={facts.style}
            options={[
              ...(styles.tables.includes(facts.style)
                ? []
                : [{ value: facts.style, says: facts.style === '' ? 'None' : facts.style }]),
              ...styles.tables.map((value) => ({ value, says: value })),
            ]}
            off={off}
            onChoose={(style) => {
              if (style !== '') whole({ style }, 'Table style')
            }}
          />
        )}
        <Chosen
          says="On the page"
          value={facts.align}
          options={sides}
          off={off}
          onChoose={(align) => {
            whole({ align }, 'Place of a table')
          }}
        />
        <Amount
          says="Rows repeated on every page"
          value={facts.headingRows}
          off={off}
          least={0}
          most={Math.min(20, table.rows)}
          onDone={(n) => {
            whole({ headingRows: Math.round(n) }, 'Repeated rows')
          }}
        />
        <Tick
          says="A row may go on over two pages"
          on={facts.rowsMayBreak}
          off={off}
          onTurn={(rowsMayBreak) => {
            whole({ rowsMayBreak }, 'Rows over pages')
          }}
        />
      </Part>
      <Part title="What the style shows">
        {facts.shows.map(({ name, says, on }) => (
          <Tick
            key={name}
            says={says}
            on={on}
            off={off}
            onTurn={(next) => {
              whole({ [name]: next }, says)
            }}
          />
        ))}
      </Part>
    </>
  )
}
