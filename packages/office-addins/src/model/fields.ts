import { isDateFormat, NumberFormats } from '@office/draw'
import type { Cell } from './selection.ts'

type Unit = Cell['kind'] | 'percent' | 'date' | 'mixed'
export interface Field {
  readonly heading: string | undefined
  readonly possibleKey: boolean
  readonly unit: Unit
  readonly formulas: number
}

function unitOf(cell: Cell, formats: NumberFormats): Unit {
  if (cell.kind !== 'number') return cell.kind
  const code = formats.code(cell.format ?? 'General')
  if (isDateFormat(code)) return 'date'
  return code.sections[0]?.shift === 2 ? 'percent' : 'number'
}

export function fieldsOf(rows: readonly (readonly Cell[])[]): readonly Field[] {
  const [header, ...data] = rows
  if (!header) return []
  const formats = new NumberFormats(), seen = new Set<string>(), repeated = new Set<string>()
  for (const cell of header) {
    if (cell.kind !== 'text') continue
    if (seen.has(cell.value)) repeated.add(cell.value)
    seen.add(cell.value)
  }
  return header.map((head, index) => {
    const heading = head.kind === 'text' && head.value.trim() !== '' && !repeated.has(head.value) ? head.value : undefined
    const keys = new Set<string | number>(), units = new Set<Unit>()
    let formulas = 0
    for (const row of data) {
      const cell = row[index]
      if (!cell) continue
      if (cell.formula !== undefined) formulas++
      if (cell.kind !== 'empty') units.add(unitOf(cell, formats))
      if (cell.kind === 'number' || cell.kind === 'text' && cell.value.trim() !== '') keys.add(cell.value)
    }
    const unit = units.size > 1 ? 'mixed' : units.values().next().value ?? 'empty'
    return { heading, possibleKey: heading !== undefined && data.length > 0 && keys.size === data.length, unit, formulas }
  })
}
