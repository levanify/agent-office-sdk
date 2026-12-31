import { atLeast, type Change, type PersonHere, type Role } from '@office/core'
import type { OpenFile } from '../artifacts/open-file.ts'
import type { Entered } from '../store/together/transaction.ts'

export interface Here {
  readonly artifact: string
  readonly branch: string
  readonly key: string
  readonly who: Entered
  readonly id: string
}
export const personHere = ({ who, id }: Here, place: string | undefined): PersonHere => ({
  id: who.person_id,
  name: who.person,
  colour: who.colour,
  connection: id,
  ...(place === undefined ? {} : { place }),
})

export function shownTo({ who }: Here, role: Role, change: Change): Change {
  const own = change.by === who.person_id && change.via === 'web' ? change : { ...change, changeId: '' }
  return atLeast(role, 'editor') ? own : { ...own, says: '', undoes: [] }
}
export function missedAs(
  here: Here,
  role: Role,
  file: OpenFile,
  missed: readonly Change[],
): readonly Change[] | undefined {
  const all = missed.map((change) => ({ change, recorded: file.changeFor(change.recorded, role) }))
  const shown = all.flatMap(({ change, recorded }) =>
    recorded === 'open it again' ? [] : [shownTo(here, role, { ...change, recorded })],
  )
  return shown.length === all.length ? shown : undefined
}
