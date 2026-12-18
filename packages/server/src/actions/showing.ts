import { type Change, type Place } from '@office/core'
import { fileOf, type ReliedOn } from '../artifacts/marks.ts'
import type { HeldFile } from '../artifacts/held.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { ChangedPlace } from '../artifacts/served-type.ts'
import type { Marks } from '../store/look.ts'
import type { Answer } from './handler.ts'

const most = 100
export const marksOf = (held: HeldFile, places: Iterable<Place>): Marks => {
  const marks: Record<string, string> = {}
  for (const place of places) { const mark = held.file.markOf(place); if (mark !== undefined) marks[place] = mark }
  return [{ file: fileOf(held.key.artifact, held.key.branch), revision: held.revision, marks }]
}
export function whatChanged(held: HeldFile, change: Change, relied: ReliedOn | undefined): { readonly body: { readonly changes: readonly unknown[]; readonly errors: readonly unknown[]; readonly moved: number; readonly notes?: readonly string[] }; readonly marks: Marks } {
  const known = new Set(relied?.get(fileOf(held.key.artifact, held.key.branch))?.keys() ?? []), all = held.file.changed(change.recorded, known)
  const first: ChangedPlace[] = [], rest: ChangedPlace[] = []
  for (const c of all) (known.has(c.place) || c.error !== undefined ? first : rest).push(c)
  const shown = [...first, ...rest].slice(0, most)
  return {
    body: {
      changes: shown.map((c) => ({ place: c.shownAt, ...(c.now === undefined ? {} : { now: c.now }), ...(c.text === undefined ? {} : { text: c.text }) })),
      errors: all.filter((c) => c.error !== undefined).slice(0, most).map((c) => ({ place: c.shownAt, error: c.error })), moved: change.recorded.moved,
      ...(all.length > most ? { notes: [`${all.length - most} more places changed. Use fetch to see them`] } : {}),
    },
    marks: marksOf(held, shown.map((c) => c.place)),
  }
}
export async function editAnswer(work: Work, opened: Opened, change: Change, relied: ReliedOn | undefined, alsoChanged: readonly { readonly id: string; readonly place: string }[]): Promise<Answer> {
  const held = opened.held.revision === change.revision ? opened.held : await work.version(opened, change.revision)
  const { body, marks } = whatChanged(held, change, relied)
  return { body: { status: 'done', change: change.id, revision: change.revision, ...(opened.draft === undefined ? {} : { draft: opened.draft.draft_id }), alsoChanged, ...body }, marks, did: { change: change.id, file: opened.row.id, branch: opened.held.key.branch, revision: change.revision, ...(alsoChanged.length === 0 ? {} : { alsoChanged }) } }
}
