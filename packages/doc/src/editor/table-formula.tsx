import { useState, type ReactNode } from 'react'
import type { EditCommand } from '@office/core'
import { Press } from '@office/draw/editor'
import type { setTableCells } from '../edits/tables/set-table-cells.ts'
import { columnLetters } from '../model/table-grid.ts'
import { Entry, Part } from './panel-fields.tsx'
import type { DocView } from './doc-view.ts'
import type { InTable } from './table-places.ts'

interface Open {
  readonly view: DocView
  readonly table: InTable
  readonly initialExpression: string | undefined
}
export function TableFormula({ view, table, initialExpression }: Open): ReactNode {
  const [value, setValue] = useState(initialExpression ?? '')
  const apply = (expression: string | null) => {
    const request: EditCommand<typeof setTableCells> = {
      edit: 'setTableCells',
      table: table.table,
      cells: columnLetters(table.fromColumn) + (table.fromRow + 1),
      expression,
    }
    view.edit([request], expression === null ? 'Keep result as text' : 'Apply table formula')
  }
  return (
    <Part title="Calculation">
      <Entry says="Table formula" hint="=SUM(ABOVE)" value={value} onChange={setValue} />
      <Press
        says="Apply formula"
        look="plain"
        off={value.trim() === '' || value.trim() === initialExpression}
        onPress={() => apply(value.trim())}
      />
      {initialExpression === undefined ? null : (
        <Press says="Keep result as text" look="plain" onPress={() => apply(null)} />
      )}
    </Part>
  )
}
