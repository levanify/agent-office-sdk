import { isRefusal, wordChanges, wordingOfBoth, type Context, type Place, type RawEdit, type StoredEdit, type WordChange } from '@office/core'
import type { HeldFile } from './held.ts'

export interface ProposedWording { readonly text: string; readonly edits: readonly StoredEdit[] }
function textAt({ file }: HeldFile, place: Place): string | undefined {
  const at = file.shownAt(place), read = at === undefined ? undefined : file.read({ what: 'content', place: at, after: undefined, limit: 2, role: 'editor' })
  if (read === undefined || isRefusal(read) || read.cells !== undefined || read.text?.length !== 1) return undefined
  return read.text[0]?.text
}
function withWords<T>(held: HeldFile, place: Place, changes: readonly WordChange[], context: Context, look: (edits: readonly StoredEdit[]) => T): T | undefined {
  const { file } = held, at = file.shownAt(place), edits = changes.map(({ from, to, text }): RawEdit => ({ edit: 'setText', at, text, part: { from, to } })), tried = at === undefined ? undefined : file.request(edits, context, { now: context.now, fresh: 'no' })
  if (tried === undefined || 'refusal' in tried) return undefined
  try { return look(tried.edits) } finally { file.takeBack(tried) }
}
export function proposedWording(main: HeldFile, branch: HeldFile, place: Place, context: Context): ProposedWording | undefined {
  const ours = textAt(main, place), theirs = textAt(branch, place), mark = branch.file.markOf(place)
  if (ours === undefined || theirs === undefined) return undefined
  const before = branch.asOf(0, () => {
    const was = textAt(branch, place)
    return was === undefined || was === theirs || withWords(branch, place, wordChanges(was, theirs), context, () => branch.file.markOf(place) === mark) !== true ? undefined : was
  })
  const both = before === undefined ? undefined : wordingOfBoth(before, ours, theirs)
  if (both === undefined || both.text === ours || both.text === theirs) return undefined
  return withWords(main, place, both.changes, context, (edits) => (textAt(main, place) === both.text ? { text: both.text, edits } : undefined))
}
