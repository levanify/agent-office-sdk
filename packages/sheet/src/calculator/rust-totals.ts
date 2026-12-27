const steady = (marks: number): boolean => (marks & 3) === marks >> 2,
  fixedAlike = (one: number, another: number): boolean =>
    (one & 1) - ((one >> 2) & 1) === (another & 1) - ((another >> 2) & 1) &&
    ((one >> 1) & 1) - ((one >> 3) & 1) === ((another >> 1) & 1) - ((another >> 3) & 1)

export const totalsAlongside: ReadonlySet<string> = new Set(['SUMIF', 'AVERAGEIF'])
export function totalsRead(
  tested: readonly number[] | undefined,
  totalled: readonly number[] | undefined,
): readonly number[] | 'as written' | undefined {
  if (tested === undefined || totalled === undefined) return undefined
  const [, marks = 0, fromRow = 0, fromColumn = 0, toRow = 0, toColumn = 0] = tested,
    [sheet = 0, own = 0, row = 0, column = 0, lastRow = 0, lastColumn = 0] = totalled,
    down = toRow - fromRow,
    across = toColumn - fromColumn
  if (lastRow - row === down && lastColumn - column === across && fixedAlike(marks, own)) return 'as written'
  if (!steady(marks)) return undefined
  return [sheet, (own & 3) * 5, row, column, row + down, column + across]
}
