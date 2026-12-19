import { isRefusal, type StoredEdit } from '@office/core'
import { withoutLost } from '@office/draw'
import type { WorkbookReader } from '../model/workbook.ts'
import { chartsEdited } from './book-charts.ts'
import { spotOfLink } from './linked-cells.ts'

export function withoutNumbers(book: WorkbookReader, lost: ReadonlySet<string>): readonly StoredEdit[] {
  const links = book.margin.links.filter((l) => lost.has(l.id)), file = chartsEdited(book)
  const steps = links.filter((l) => l.kind !== 'embeds').flatMap((l) => {
    const at = spotOfLink(l.at)
    return at === undefined || book.sheet(at.sheet)?.cell(at.row, at.column) === undefined ? [] : [{ do: 'cells', sheet: at.sheet, styles: [], cells: [{ row: at.row, column: at.column, content: { typed: { error: '#REF!' } } }] }]
  })
  const charts = [...new Set(links.filter((l) => l.kind === 'embeds').map((l) => l.at))].flatMap((at) => { const step = withoutLost(file, at, (l) => lost.has(l.id)); return step === undefined || isRefusal(step) ? [] : [step] })
  return [...(steps.length === 0 ? [] : [{ edit: 'putBack', version: 1, recorded: { steps } }]), ...(charts.length === 0 ? [] : [{ edit: 'updateLinks', version: 1, recorded: { links: [], charts } }])]
}
