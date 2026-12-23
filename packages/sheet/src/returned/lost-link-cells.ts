import type { Workbook } from '../model/open-workbook.ts'
import type { Scalar } from '../model/cell.ts'
import { cellAt, opened, put, valueAt, type written } from '../file/made-file.ts'
import { whatLeaves } from '../file/what-leaves.ts'

interface Held {
  readonly place: string
  readonly value: Scalar
}
const lostLinks = (book: Workbook): readonly string[] =>
  whatLeaves(book, 'full')
    .replaced.filter((one) => one.why === 'lost link')
    .map((one) => one.place)
function cellKey(book: Workbook, place: string): string {
  const found = book.find(place)
  if (found === undefined) throw new Error(`There is no ${place}`)
  return `${found.sheet.id}:${found.area.fromRow}:${found.area.fromColumn}`
}
export function heldAsValues(before: Workbook, gave: Workbook, after: Workbook): readonly Held[] {
  const given = new Map(lostLinks(before).map((place) => [cellKey(before, place), valueAt(gave, place)]))
  return lostLinks(after).flatMap((place) => {
    const value = given.get(cellKey(after, place))
    return value === undefined ? [] : [{ place, value }]
  })
}
export function formulasLeftAt(before: Workbook, places: readonly string[], after: Workbook): number {
  return places.filter((place) => {
    const found = before.find(place)
    return (
      found !== undefined &&
      after.sheet(found.sheet.id)?.cell(found.area.fromRow, found.area.fromColumn)?.formula !== undefined
    )
  }).length
}
export function withValuesAt(book: Workbook, held: readonly Held[]): Workbook {
  for (const { place, value } of held)
    put(book, place, { typed: value, rich: undefined, formula: undefined, result: undefined })
  return book
}
export function wrongAt({ place, value }: Held, theirs: Workbook, next: ReturnType<typeof written>): readonly string[] {
  const came = cellAt(theirs, place),
    left = cellAt(opened(next.bytes), place),
    listed = next.notCurrent.find((one) => one.place === place),
    said = JSON.stringify(value)
  const wrong: string[] = []
  if (came?.formula !== undefined || JSON.stringify(came?.typed) !== said)
    wrong.push(`${place}: the upload does not hold ${said}`)
  if (left?.formula !== undefined) wrong.push(`${place}: the next copy holds a formula without its workbook`)
  if (next.notes?.some((note) => note.includes(place)) !== true)
    wrong.push(`${place}: the next copy does not tell about it`)
  const want = listed === undefined ? said : '{"error":"#N/A"}'
  if (JSON.stringify(left?.typed) !== want) wrong.push(`${place}: the next copy does not hold ${want}`)
  if (listed !== undefined && (!listed.formulaRemoved || JSON.stringify(listed.lastKnown) !== said))
    wrong.push(`${place}: the last number is not told`)
  return wrong
}
export function withoutNotesAt(book: Workbook, held: readonly Held[]): Workbook {
  for (const { place } of held) {
    const found = book.find(place)
    if (found === undefined) continue
    const { sheet, area } = found
    book.putPart(
      sheet.id,
      'notes',
      sheet.parts.notes.filter((n) => n.ours !== true || n.row !== area.fromRow || n.column !== area.fromColumn),
    )
  }
  return book
}
