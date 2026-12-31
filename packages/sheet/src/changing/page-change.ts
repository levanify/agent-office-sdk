import { Schema } from 'effect'
import { areaName } from '../model/place.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Area } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { Page } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { headingCode, papers, type PageInput } from './page-input.ts'
import { locate, type Located } from './where.ts'

type Wrong = Refusal<'invalid' | 'deleted' | 'not_allowed'>
function onSheet(
  book: WorkbookReader,
  sheet: SheetReader,
  address: string,
  whole?: 'rows' | 'columns',
): Located | Wrong {
  const found = locate(book, address)
  if (isRefusal(found)) return found
  if (found.sheet.id !== sheet.id) return refuse('invalid', `${address} is on another sheet`)
  return whole !== undefined && found.whole !== whole
    ? refuse('invalid', `Name whole ${whole}, such as ${sheet.name}!${whole === 'rows' ? '1:2' : 'A:B'}`)
    : found
}
export function pageAfter(book: WorkbookReader, sheet: SheetReader, said: PageInput): Page | Wrong {
  const { page } = sheet.parts,
    {
      printArea,
      repeatRows,
      repeatColumns,
      breaksBeforeRows,
      breaksBeforeColumns,
      header,
      footer,
      margins,
      paper,
      direction,
      scale,
      fitWide,
      fitTall,
      ...flags
    } = said
  const areas: Area[] = [],
    rowBreaks: RowKey[] = [],
    columnBreaks: ColumnKey[] = []
  for (const address of printArea === undefined || printArea === null
    ? []
    : typeof printArea === 'string'
      ? [printArea]
      : printArea) {
    const found = onSheet(book, sheet, address)
    if (isRefusal(found)) return found
    areas.push(found.area)
  }
  for (const address of breaksBeforeRows ?? []) {
    const found = onSheet(book, sheet, address),
      key = isRefusal(found) ? undefined : sheet.rows.keyAt(found.box.fromRow - 1)
    if (isRefusal(found)) return found
    if (key === undefined) return refuse('invalid', 'The first row begins a page already')
    rowBreaks.push(key)
  }
  for (const address of breaksBeforeColumns ?? []) {
    const found = onSheet(book, sheet, address),
      key = isRefusal(found) ? undefined : sheet.columns.keyAt(found.box.fromColumn - 1)
    if (isRefusal(found)) return found
    if (key === undefined) return refuse('invalid', 'The first column begins a page already')
    columnBreaks.push(key)
  }
  if (new Set(areas.map((area) => areaName(sheet.id, area))).size !== areas.length)
    return refuse('invalid', 'Name each print area only once')
  if (new Set(rowBreaks).size !== rowBreaks.length || new Set(columnBreaks).size !== columnBreaks.length)
    return refuse('invalid', 'Name each page break only once')
  const rows = repeatRows === undefined || repeatRows === null ? undefined : onSheet(book, sheet, repeatRows, 'rows'),
    columns =
      repeatColumns === undefined || repeatColumns === null ? undefined : onSheet(book, sheet, repeatColumns, 'columns')
  if (isRefusal(rows)) return rows
  if (isRefusal(columns)) return columns
  const fits = fitWide !== undefined || fitTall !== undefined,
    sized = fits
      ? { scale: undefined, fitWide: fitWide ?? page.fitWide, fitTall: fitTall ?? page.fitTall }
      : scale === undefined
        ? {}
        : { scale, fitWide: undefined, fitTall: undefined }
  const text = (next: PageInput['header'], old: string | undefined): string | undefined =>
    next === undefined ? old : next === null ? undefined : headingCode(next)
  return Schema.decodeUnknownSync(Page)({
    ...page,
    ...flags,
    ...sized,
    ...(paper === undefined ? {} : { paper: papers[paper] }),
    ...(direction === undefined ? {} : { landscape: direction === 'landscape' }),
    margins: {
      ...page.margins,
      ...Object.fromEntries(
        Object.entries(margins ?? {}).flatMap(([side, points]) => (points === undefined ? [] : [[side, points / 72]])),
      ),
    },
    header: text(header, page.header),
    footer: text(footer, page.footer),
    printAreas: printArea === undefined ? page.printAreas : areas,
    repeatRows: repeatRows === undefined ? page.repeatRows : rows?.area,
    repeatColumns: repeatColumns === undefined ? page.repeatColumns : columns?.area,
    rowBreaks: breaksBeforeRows === undefined ? page.rowBreaks : rowBreaks,
    columnBreaks: breaksBeforeColumns === undefined ? page.columnBreaks : columnBreaks,
  })
}
