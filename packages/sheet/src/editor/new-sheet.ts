import { addSheet } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'

export function freeName(view: SheetView, start: string): string {
  const taken = new Set(view.book.sheets.map((s) => s.name.toLowerCase()))
  let n = 1
  while (taken.has(`${start}${n}`.toLowerCase())) n++
  return `${start}${n}`
}
export function addTab(view: SheetView): void {
  const name = freeName(view, 'Sheet'), at = view.book.sheets.findIndex((s) => s.id === view.sheet.id)
  if (!view.edit([addSheet(name, at + 2)], 'Add a sheet')) return
  const made = view.book.sheetNamed(name)
  if (made !== undefined) view.showSheet(made.id)
}
