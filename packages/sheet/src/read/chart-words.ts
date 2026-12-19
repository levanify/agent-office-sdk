import { chartSays, openChart } from '@office/draw'
import { chartNow } from '../calculator/chart-cells.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export function chartWords(book: WorkbookReader, drawing: Drawing, inFull: boolean): string {
  const now = chartNow(book, drawing), opened = now === undefined ? undefined : openChart(now.files), called = drawing.name.trim() === '' ? 'Chart without a name' : `Chart ${drawing.name}`
  const why = opened?.kind === 'kept' ? opened.why : 'It is of a newer kind'
  if (now === undefined || opened === undefined || opened.kind === 'kept') return inFull ? `${called}. We show and keep it, but cannot read it. ${why}` : called
  const { kind, title, columns, rows, more, notes } = chartSays(opened.chart), about = `${called}: ${kind}${title === '' ? '' : `, "${title}"`}`
  return inFull ? [about, columns.join(' | '), ...rows.map((r) => r.join(' | ')), ...(more > 0 ? [`and ${more} more rows`] : []), ...notes, ...(now.broken === undefined ? [] : [now.broken])].join('\n') : about
}
