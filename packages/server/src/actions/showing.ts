import { placeFrom, type Change, type ChangedPlace, type Place } from '@office/core'
import { dependentsOf, withDependents } from '../artifacts/linked-numbers.ts'
import { fileOf } from '../artifacts/marks.ts'
import type { HeldFile } from '../artifacts/held.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { Marks } from '../store/look.ts'
import type { Answer } from './handler.ts'

const most = 40
const marksAt = (held: HeldFile, places: Iterable<string>): Readonly<Record<string, string>> => {
  const marks: Record<string, string> = {}
  for (const place of places) { const mark = held.file.markOf(placeFrom(place)); if (mark !== undefined) marks[place] = mark }
  return marks
}
export const marksOf = (held: HeldFile, places: Iterable<Place>): Marks => [{ file: fileOf(held.key.artifact, held.key.branch), revision: held.revision, marks: marksAt(held, places) }]
const entry = ({ shownAt, was, now, text, wrote }: ChangedPlace): unknown => ({ place: shownAt, ...(was === undefined ? {} : { was }), ...(now === undefined ? {} : { now }), ...(text === undefined ? {} : { text }), ...(wrote === undefined ? {} : { wrote }) })
export interface Had { readonly read: ReadonlySet<string>; readonly fitting: ReadonlyMap<string, string> }
export interface Also { readonly id: string; readonly place: string }
export async function editAnswer(work: Work, { row, held, draft }: Opened, change: Change, { read, fitting }: Had, alsoChanged: readonly Also[]): Promise<Answer> {
  const { places, errors, notes, moved, notWritten } = held.file.changed(change.recorded, { read, most }), now = marksAt(held, fitting.keys()), again = [...fitting].flatMap(([place, mark]) => ((now[place] ?? '') === mark ? [] : [[place, now[place] ?? ''] as const]))
  const marks: Marks = [{ file: fileOf(held.key.artifact, held.key.branch), revision: held.revision, marks: { ...marksAt(held, places.map((c) => c.place)), ...Object.fromEntries(again) }, own: again.map(([place]) => place).filter((p) => !notWritten.has(p)) }]
  const body = {
    status: 'done', change: change.id, revision: change.revision, ...(draft === undefined ? {} : { draft: draft.draft_id }), ...(moved === undefined ? {} : { moved }), changes: places.map(entry), errors, alsoChanged,
    ...(draft === undefined ? withDependents(await dependentsOf(work, held)) : {}), ...(notes.length === 0 ? {} : { notes }),
  }
  return { body, marks, did: { file: row.id, branch: held.key.branch, body, marks } }
}
