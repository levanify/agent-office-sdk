import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Box } from '../model/address.ts'
import type { AxisReader, Run } from '../model/axis.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { linesOf } from './runs.ts'
import { locate } from './where.ts'

export interface SaidLines { readonly sheet: SheetReader; readonly spans: readonly (readonly [number, number])[] }
export function linesSaid(book: WorkbookReader, said: string | readonly string[], way: 'rows' | 'columns'): SaidLines | Refusal<'invalid' | 'deleted' | 'not_allowed'> {
  const spans: (readonly [number, number])[] = [], example = way === 'rows' ? 'Revenue!5:7' : 'Revenue!B:C'
  let sheet: SheetReader | undefined
  for (const text of typeof said === 'string' ? [said] : said) {
    const found = locate(book, way === 'columns' && /![A-Za-z]{1,3}$/.test(text) ? `${text}:${text.slice(text.lastIndexOf('!') + 1)}` : text)
    if (isRefusal(found)) return found
    if (found.whole !== way) return refuse('invalid', `Name whole ${way}, such as ${example}, and not "${text}"`)
    if (sheet !== undefined && sheet.id !== found.sheet.id) return refuse('invalid', 'Name lines of one sheet at a time')
    sheet = found.sheet
    const span = way === 'rows' ? [found.box.fromRow, found.box.toRow] as const : [found.box.fromColumn, found.box.toColumn] as const
    if (spans.some(([from, to]) => span[0] <= to && span[1] >= from)) return refuse('invalid', `"${text}" names a ${way === 'rows' ? 'row' : 'column'} twice`)
    spans.push(span)
  }
  return sheet === undefined ? refuse('invalid', `Name the ${way}, such as ${example}`) : { sheet, spans: spans.sort(([a], [b]) => a - b) }
}
function spansOf<Name extends string>(axis: AxisReader<Name>, runs: readonly Run<Name>[]): readonly (readonly [number, number])[] | undefined {
  const spans = linesOf(axis, runs), wanted = runs.reduce((n, run) => n + run.count, 0)
  return spans.reduce((n, [from, to]) => n + to - from + 1, 0) === wanted && wanted > 0 ? joinedSpans(spans) : undefined
}
function joinedSpans(spans: readonly (readonly [number, number])[]): readonly (readonly [number, number])[] {
  const found: (readonly [number, number])[] = []
  for (const span of spans) { const last = found.at(-1); if (last?.[1] === span[0] - 1) found[found.length - 1] = [last[0], span[1]]; else found.push(span) }
  return found
}
export const rowBoxes = (sheet: SheetReader | undefined, runs: readonly Run<'RowKey'>[]): readonly Box[] | undefined => (sheet === undefined ? undefined : spansOf(sheet.rows, runs)?.map(([fromRow, toRow]) => ({ fromRow, toRow, fromColumn: 1, toColumn: mostColumns })))
export const columnBoxes = (sheet: SheetReader | undefined, runs: readonly Run<'ColumnKey'>[]): readonly Box[] | undefined => (sheet === undefined ? undefined : spansOf(sheet.columns, runs)?.map(([fromColumn, toColumn]) => ({ fromColumn, toColumn, fromRow: 1, toRow: mostRows })))
