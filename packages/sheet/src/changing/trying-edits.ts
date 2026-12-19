import { writtenWorkbook, type WrittenBook } from '../calculator/written-workbook.ts'
import { hashed } from '../values/hashing.ts'
import type { Recorded } from '@office/core'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { seenText } from './seen-text.ts'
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
export function unlikeOrders(start: OpenSheet, ones: readonly Asked[], others: readonly Asked[]): readonly string[] {
  const bytes = start.save(), asked = (edits: readonly Asked[], n: number): readonly (readonly [string, Recorded])[] => edits.flatMap((edit) => { const tried = openSheet(bytes).request([edit], contextOf(`u_${n}`, `w${n}x`), atNine); return 'refusal' in tried ? [] : [[JSON.stringify(edit), tried] as const] })
  const second = asked(others, 2), reading = openSheet(bytes)
  const ends = (order: readonly Recorded[]): string | undefined => { const copy = openSheet(bytes); return order.some((change) => 'refusal' in copy.accept(change.edits, atNine)) ? undefined : seenText(copy.reader, 'without looks') }
  return asked(ones, 1).flatMap(([one, first]) => second.flatMap(([other, then]) => {
    if (reading.clashes(first.touched, then.touched) || reading.clashes(then.touched, first.touched)) return []
    const here = ends([first, then]), there = ends([then, first])
    return here === undefined || there === undefined || here === there ? [] : [`${one} and ${other}`]
  }))
}
