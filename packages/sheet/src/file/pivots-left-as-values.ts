import { pivotsOn } from '../model/pivot-status.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const mostNamed = 20
function namesOf(places: readonly string[]): string {
  const more = places.length - mostNamed
  return places.slice(0, mostNamed).join(', ') + (more > 0 ? ` and ${more} more` : '')
}
export function pivotsLeftAsValues(
  book: WorkbookReader,
  sheets: readonly SheetReader[] = book.sheets,
): readonly string[] {
  const all = sheets.flatMap((sheet) => pivotsOn(book, sheet)),
    old = all.filter((pivot) => pivot.state !== 'current'),
    places = (some: typeof all) => namesOf(some.map((pivot) => pivot.at))
  return [
    ...(all.length === 0
      ? []
      : [`This copy holds plain values instead of the pivot at ${places(all)}. They cannot be refreshed.`]),
    ...(old.length === 0
      ? []
      : [
          `The pivot at ${places(old)} was not up to date, so these values can be old. Refresh it and make a new copy.`,
        ]),
  ]
}
