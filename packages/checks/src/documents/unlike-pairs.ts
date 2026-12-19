import type { RawEdit, Recorded } from '@office/core'
import { contextFrom, openedFrom, settling, type OpenDocument } from './sample-document.ts'
import { whereTheyDiffer } from './two-author-chains.ts'

interface Asked { readonly edit: string; readonly done: Recorded }
type Ended = string | { readonly file: OpenDocument; readonly later: Recorded }
const asked = (start: Uint8Array, edits: readonly RawEdit[], who: string): readonly Asked[] => edits.flatMap((edit) => { const done = openedFrom(start).request([edit], contextFrom(who), settling); return 'refusal' in done ? [] : [{ edit: JSON.stringify(edit), done }] })
function ended(start: Uint8Array, before: Recorded, then: Recorded): Ended {
  const file = openedFrom(start)
  file.replay(before)
  if (file.clashes(then.touched, before.touched)) return 'clash'
  const later = file.accept(then.edits, settling)
  return 'refusal' in later ? later.refusal.refused : { file, later }
}
function isTakenBack(start: Uint8Array, { file, later }: Exclude<Ended, string>, first: Recorded, second: Recorded): boolean {
  if (file.clashes(first.touched, later.touched) || 'refusal' in file.accept(first.undo, settling, {}, 'undo')) return true
  const alone = openedFrom(start)
  alone.replay(second)
  return whereTheyDiffer(file, alone, true) === undefined
}
export function unlikePairs(start: Uint8Array, ones: readonly RawEdit[], others: readonly RawEdit[]): readonly string[] {
  const second = asked(start, others, 'b')
  return asked(start, ones, 'a').flatMap((one) => second.flatMap((other): readonly string[] => {
    const here = ended(start, one.done, other.done), there = ended(start, other.done, one.done), pair = `${one.edit} and ${other.edit}`
    if (typeof here === 'string' || typeof there === 'string') return typeof here === typeof there || (pair.includes('"addComment"') && [here, there].includes('changed_since')) ? [] : [`${pair}: ${typeof here === 'string' ? here : 'both'}, ${typeof there === 'string' ? there : 'both'}`]
    const differs = whereTheyDiffer(here.file, there.file)
    return differs !== undefined ? [`${pair}: ${differs}`] : isTakenBack(start, here, one.done, other.done) ? [] : [`${pair}, the first taken back`]
  }))
}
