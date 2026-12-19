import { quotedSheet } from './address.ts'
import { holdsCells, noCellsText } from './holds-cells.ts'
import { readAreaName } from './place.ts'
import type { WorkbookReader } from './workbook.ts'

interface Corner { readonly sheet: string; readonly row: number; readonly column: number }
export function commentCorner(at: string): Corner | undefined {
  const named = readAreaName(at)
  return named === undefined ? undefined : { sheet: named.sheet, row: named.rows?.from ?? 1, column: named.columns?.from ?? 1 }
}
export const commentOn = (book: WorkbookReader, on: Corner): string | undefined =>
  book.margin.comments.find((c) => { const at = commentCorner(c.at); return at?.sheet === on.sheet && at.row === on.row && at.column === on.column })?.id
export const commentStays = (spot: string, comment: string): string => `${spot} has the comment ${comment}, and Excel keeps either a note or a comment on a cell. Answer it with replyToComment, or delete it first with deleteComment`
export function whyNoComment(book: WorkbookReader, at: string): string | undefined {
  const on = commentCorner(at), sheet = book.sheets.find((s) => s.id === on?.sheet)
  if (on === undefined || sheet === undefined) return undefined
  if (!holdsCells(book, sheet)) return noCellsText(sheet)
  if (!sheet.parts.notes.some((n) => n.row === on.row && n.column === on.column)) return undefined
  return `A cell there on ${quotedSheet(sheet.name)} has a note, and Excel keeps either a note or a comment on a cell. Change the note with setNote, or take it away first with setNote and the text null`
}
