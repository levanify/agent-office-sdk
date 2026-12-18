import type { ReactNode } from 'react'
import { usePart } from '@office/draw/editor'
import { columnLetters } from '../model/address.ts'
import type { SheetView } from './sheet-view.ts'
import type { Spot } from './states/choosing.ts'

export const cellId = (id: string, { row, column }: Spot): string => `${id}-r${row}c${column}`
export function ReaderCopy({ view, id }: { readonly view: SheetView; readonly id: string }): ReactNode {
  const { sheet, rows, columns, rowCount, columnCount, says } = usePart(view.followers, 'read', () => view.read.now)
  return <div className="ao-unseen">
    <table role="grid" id={`${id}-cells`} aria-label={sheet} aria-rowcount={rowCount} aria-colcount={columnCount}>
      <thead><tr><td />{columns.map((column) => <th key={column} scope="col" aria-colindex={column}>{columnLetters(column)}</th>)}</tr></thead>
      <tbody>{rows.map(({ row, cells }) => <tr key={row} aria-rowindex={row}><th scope="row">{row}</th>{cells.map(({ column, text, chosen }) => <td key={column} role="gridcell" id={cellId(id, { row, column })} aria-colindex={column} aria-selected={chosen}>{text}</td>)}</tr>)}</tbody>
    </table>
    <p role="status">{says}</p>
  </div>
}
