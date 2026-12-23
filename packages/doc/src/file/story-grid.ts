import type { StoryCell, StoryTable } from './story-parts.ts'

export type StorySeat =
  | { readonly part: 'start' | 'below'; readonly column: number; readonly wide: number; readonly cell: StoryCell }
  | { readonly part: 'empty'; readonly column: number; readonly wide: 1 }
export function seatsOf({ widths, rows }: StoryTable): readonly (readonly StorySeat[])[] {
  const above = new Map<number, { readonly cell: StoryCell; readonly wide: number; readonly left: number }>()
  return rows.map((row) => {
    const seats: StorySeat[] = [],
      starts = new Map(row.cells.map((cell) => [cell.column, cell]))
    for (let column = 0; column < widths.length;) {
      const over = above.get(column),
        cell = starts.get(column)
      if (over !== undefined) {
        seats.push({ part: 'below', column, wide: over.wide, cell: over.cell })
        if (over.left === 1) above.delete(column)
        else above.set(column, { ...over, left: over.left - 1 })
        column += over.wide
        continue
      }
      if (cell === undefined) {
        seats.push({ part: 'empty', column, wide: 1 })
        column++
        continue
      }
      const next = Math.min(widths.length, ...[...above.keys()].filter((at) => at > column)),
        wide = Math.min(cell.wide, next - column)
      seats.push({ part: 'start', column, wide, cell })
      if (cell.tall > 1) above.set(column, { cell, wide, left: cell.tall - 1 })
      column += wide
    }
    return seats
  })
}
