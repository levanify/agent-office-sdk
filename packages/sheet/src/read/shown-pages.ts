import { Amount, refuse, type Refusal } from '@office/core'
import { formatNumber, type FontBook, type Pages } from '@office/draw'
import { sheetPages, type PrintOptions } from '../layout/print.ts'
import { TooMuchToDraw } from '../layout/page-breaks.ts'
import { areaIn } from '../model/boxes.ts'
import type { Page } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { serialFor } from '../values/dates.ts'
import { notThere, spotAt } from './places.ts'
import { seenWith } from './seen-with.ts'

export function pagesAt(
  book: WorkbookReader,
  place: string | undefined,
  fonts: FontBook,
  title?: string,
  now?: string,
): Pages | Refusal {
  try {
    return pagesOf(book, place, { fonts, title, ...(now === undefined ? {} : printedAt(now)) })
  } catch (problem) {
    if (problem instanceof TooMuchToDraw) return refuse('too_large', problem.message)
    throw problem
  }
}
function printedAt(now: string): Pick<PrintOptions, 'date' | 'time'> {
  const [year = 0, month = 0, day = 0, hour = 0, minute = 0] = (now.match(/\d+/g) ?? []).map(Number)
  return {
    date: formatNumber(serialFor(year, month, day) ?? 0, 'm/d/yyyy').text,
    time: formatNumber((hour * 60 + minute) / 1440, 'h:mm AM/PM').text,
  }
}
function pagesOf(book: WorkbookReader, place: string | undefined, options: PrintOptions): Pages | Refusal {
  const spot = place === undefined ? undefined : spotAt(book, place)
  if (place === undefined) return sheetPages(book, options)
  if (spot === undefined) return notThere(book, place)
  const { sheet, box, whole } = spot,
    area = whole === 'sheet' ? undefined : areaIn(sheet, box),
    page: Page = {
      ...sheet.parts.page,
      printAreas: area === undefined ? [] : [area],
      rowBreaks: [],
      columnBreaks: [],
      fitWide: Amount.parse(1),
      fitTall: Amount.parse(1),
    }
  return sheetPages(
    area === undefined
      ? book
      : seenWith(book, { parts: ({ id, parts }) => (id === sheet.id ? { ...parts, page } : parts) }),
    { ...options, sheets: [sheet.id] },
  )
}
