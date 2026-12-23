import { isRefusal } from '@office/core'
import { columnSaid, comparesOrder, firstNumber } from '../calculator/filtering.ts'
import { readTyped, textForTyping, type Reading } from '../changing/typed-text.ts'
import type { Box } from '../model/address.ts'
import { readingAt } from './cell-words.ts'
import type { SheetView } from './sheet-view.ts'

function readingUnder({ book, sheet }: SheetView, box: Box, said: string): Reading | undefined {
  const column = columnSaid(sheet, box, said, true),
    row = isRefusal(column) ? undefined : firstNumber(sheet, box, column)
  if (isRefusal(column) || row === undefined) return undefined
  return readingAt(book, sheet, {
    row: sheet.rows.positionOf(row) ?? box.fromRow,
    column: sheet.columns.positionOf(column) ?? box.fromColumn,
  })
}
interface Limit {
  readonly is: string
  readonly value: string | number
}
const changed = <One extends Limit>(limits: readonly One[], change: (value: string) => string): One[] =>
  limits.map((limit) => (comparesOrder(limit.is) ? { ...limit, value: change(String(limit.value)) } : limit))
export function typedLimits<One extends Limit>(
  view: SheetView,
  box: Box,
  column: string,
  limits: readonly One[],
): One[] {
  const reading = readingUnder(view, box, column)
  return changed(limits, (typed) => {
    const value = reading === undefined ? typed : readTyped(typed, { ...reading, format: 'General' }).value
    return typeof value === 'number' ? String(value) : typed
  })
}
export function shownLimits<One extends Limit>(
  view: SheetView,
  box: Box,
  column: string,
  limits: readonly One[],
): One[] {
  const reading = readingUnder(view, box, column)
  return changed(limits, (value) =>
    reading === undefined || value.trim() === '' || Number.isNaN(Number(value))
      ? value
      : textForTyping(Number(value), false, reading),
  )
}
