import { useState, type ReactNode } from 'react'
import { isRefusal } from '@office/core'
import { Part, usePart, Written } from '@office/draw/editor'
import { rangeNamed } from '../model/table-cells.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import { addressOfCells } from './chosen-cells.ts'
import type { Open } from './panel-fields.tsx'

export function TableGridPanel({ view }: Open): ReactNode {
  const [error, setError] = useState<string>()
  const box = usePart(view.followers, 'state', () => view.facts.cells)
  const [id] = view.choice.shapes
  if (id === undefined) return null
  const select = (value: string) => {
    const table = tableIn(view.elementOf(id))
    if (!table) return
    const range = rangeNamed(table, value)
    if (isRefusal(range)) {
      setError(range.message)
      return
    }
    const rows = rowIds(table),
      columns = columnIds(table)
    const cell = (y: number, x: number) => {
      const row = rows[y],
        column = columns[x]
      return row === undefined || column === undefined ? undefined : { row, column }
    }
    const from = cell(range.top, range.left),
      to = cell(range.bottom, range.right)
    if (!from || !to) return
    setError(undefined)
    view.send({ kind: 'choose', with: { kind: 'cells', table: id, cells: { from, to } } })
    view.revealChosen()
  }
  return (
    <Part title="Table range">
      <Written
        key={error}
        says="Select cells"
        hint="B2, A1:C3 or all"
        value={box ? addressOfCells(box) : ''}
        onDone={select}
      />
      {error === undefined ? null : <p role="alert">{error}</p>}
    </Part>
  )
}
