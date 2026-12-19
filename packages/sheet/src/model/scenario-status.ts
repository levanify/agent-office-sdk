import { quotedSheet, writeBox } from './address.ts'
import { shownValue, type Scalar } from './cell.ts'
import type { SheetReader } from './workbook.ts'

export interface ScenarioInfo {
  readonly sheet: string
  readonly name: string
  readonly inputs: readonly {
    readonly at?: string
    readonly saved: Scalar
    readonly current?: Scalar
    readonly state: 'deleted' | 'formula' | 'same' | 'changed'
  }[]
}
export function scenariosOn(sheet: SheetReader): readonly ScenarioInfo[] {
  return (sheet.parts.scenarios ?? []).map(({ name, inputs }) => ({
    name, sheet: sheet.name,
    inputs: inputs.map(({ row, column, value: saved }) => {
      const r = sheet.rows.positionOf(row), c = sheet.columns.positionOf(column)
      if (r === undefined || c === undefined) return { saved, state: 'deleted' }
      const cell = sheet.cell(row, column), current = shownValue(cell)
      const at = quotedSheet(sheet.name) + '!' + writeBox({ fromRow: r, fromColumn: c, toRow: r, toColumn: c })
      return { at, saved, current, state: cell?.formula !== undefined || cell?.spilledFrom !== undefined ? 'formula' : current === saved ? 'same' : 'changed' }
    }),
  }))
}
