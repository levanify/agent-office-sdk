import { Schema } from 'effect'
import { Amount, refuse, type Refusal } from '@office/core'
import type { FontBook, Pages } from '@office/draw'
import { printedAt } from '../calculator/printed-moment.ts'
import { sheetPages, type PrintOptions } from '../layout/print.ts'
import { TooMuchToDraw } from '../layout/page-breaks.ts'
import { areaIn } from '../model/boxes.ts'
import type { Page } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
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
      fitWide: Schema.decodeUnknownSync(Amount)(1),
      fitTall: Schema.decodeUnknownSync(Amount)(1),
    }
  return sheetPages(
    area === undefined
      ? book
      : seenWith(book, { parts: ({ id, parts }) => (id === sheet.id ? { ...parts, page } : parts) }),
    { ...options, sheets: [sheet.id] },
  )
}
