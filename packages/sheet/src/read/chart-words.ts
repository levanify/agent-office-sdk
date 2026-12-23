import { chartSays, errorRanges, nameOf, shownSeries, openChart } from '@office/draw'
import { chartNow, shownReference } from '../calculator/chart-cells.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export function chartWords(book: WorkbookReader, drawing: Drawing, inFull: boolean, original = false): string {
  const now = chartNow(book, drawing),
    opened = now === undefined ? undefined : openChart(now.files),
    called = drawing.name.trim() === '' ? 'Chart without a name' : `Chart ${drawing.name}`
  const why = opened?.kind === 'kept' ? opened.why : 'It is of a newer kind'
  if (now === undefined || opened === undefined || opened.kind === 'kept')
    return inFull ? `${called}. We show and keep it, but cannot read it. ${why}` : called
  const { kind, title, columns, rows, more, notes } = chartSays(opened.chart, { original }),
    about = `${called}: ${kind}${title === '' ? '' : `, "${title}"`}`
  return inFull
    ? [
        about,
        columns.join(' | '),
        ...rows.map((r) => r.join(' | ')),
        ...(more > 0 ? [`and ${more} more rows`] : []),
        ...notes,
        ...(original ? [] : shownSeries(opened.chart.spec)).flatMap((series, index) => {
          const ranges = errorRanges(series.kept, (from) => shownReference(from, book))
          return ranges === undefined
            ? []
            : [nameOf(series, index) + ' · error ranges plus ' + ranges.plus + ' and minus ' + ranges.minus]
        }),
        ...(now.broken === undefined ? [] : [now.broken]),
      ].join('\n')
    : about
}
