import { columnLetters, type Box } from './address.ts'
import { filledIn, type Occupied } from './filled-cells.ts'
import type { SheetReader } from './workbook.ts'
export const mergeContent = (sheet: SheetReader, box: Box): readonly Occupied[] =>
  [...filledIn(sheet, box)]
    .filter(({ row, column }) => {
      const cell = sheet.cell(row, column)
      return cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined)
    })
    .sort((a, b) => (a.at.row === b.at.row ? a.at.column - b.at.column : a.at.row - b.at.row))

interface Displaced extends Occupied {
  readonly moveTo?: string
}
export function mergeChanges(sheet: SheetReader, box: Box, how: 'merge' | 'across' | 'split'): readonly Displaced[] {
  if (how === 'split') return []
  const changes: Displaced[] = []
  let previous: number | undefined
  for (const spot of mergeContent(sheet, box)) {
    const row = how === 'across' ? spot.at.row : box.fromRow
    if (row === previous) changes.push(spot)
    else {
      previous = row
      if (spot.at.row !== row || spot.at.column !== box.fromColumn)
        changes.push({ ...spot, moveTo: columnLetters(box.fromColumn) + row })
    }
  }
  return changes
}

export function effectOf({ at, moveTo }: Displaced): string {
  const cell = columnLetters(at.column) + at.row
  return moveTo === undefined ? 'Remove ' + cell : 'Move ' + cell + ' to ' + moveTo
}
