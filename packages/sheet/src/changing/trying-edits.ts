import { writtenWorkbook, type WrittenBook } from '../calculator/written-workbook.ts'
import { hashed } from '../values/hashing.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'

export type Asked = Readonly<Record<string, unknown>> & { readonly edit: string }
export const made = (sheets: WrittenBook['sheets'], names: WrittenBook['names'] = {}): OpenSheet => openSheet(calculated(writtenWorkbook({ sheets, names })))
export function doing(file: OpenSheet, ...edits: readonly Asked[]): OpenSheet {
  for (const edit of edits) done(file.request([edit], contextOf('u_1', `k${hashed(JSON.stringify(edit))}x${file.reader.sheets.length}`), atNine))
  return file
}
export function refusedFor(file: OpenSheet, edit: Asked): string {
  const before = stateText(file.reader), tried = file.request([edit], contextOf(), atNine)
  if (stateText(file.reader) !== before) return 'it was changed'
  return 'refusal' in tried ? tried.refusal.refused : 'it was done'
}
export function undone(file: OpenSheet, edit: Asked): boolean {
  const before = stateText(file.reader), change = done(file.request([edit], contextOf(), atNine))
  done(file.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore]))
  return stateText(file.reader) === before
}
export function bothClash(start: OpenSheet, one: Asked, other: Asked): readonly boolean[] {
  const bytes = start.save(), [a, b] = [one, other].map((edit, i) => done(openSheet(bytes).request([edit], contextOf(`u_${i + 1}`, `w${i}x`), atNine)))
  return a === undefined || b === undefined ? [] : [openSheet(bytes).clashes(a.touched, b.touched), openSheet(bytes).clashes(b.touched, a.touched)]
}
