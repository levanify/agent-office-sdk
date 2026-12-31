import { Effect } from 'effect'
import { type DatabaseTrouble, DatabaseError } from '../store/db/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { folder } from '../store/folder.ts'
import { grant } from '../store/grant.ts'
import { workspace } from '../store/workspace.ts'
import { DoorShut, freshId, type Entered, type Transaction } from '../store/together/transaction.ts'
import { folders } from '../store/together/folders.ts'
import { needs, notThere, roleFrom } from './roles.ts'

export interface Location {
  readonly workspace: string
  readonly folder: string | null
}

export const myFiles = Effect.fn('myFiles')(function* (
  tx: Transaction,
  who: Entered,
): Effect.fn.Return<string, DatabaseTrouble> {
  const there = yield* tx.one(workspace.mine, {})
  if (there !== undefined) return there.id
  const id = freshId('w')
  yield* tx.tell(workspace.add, { id, name: 'My files', personal: true, zone: 'UTC' })
  const now = (yield* tx.one(workspace.mine, {}))?.id ?? id
  yield* tx.tell(grant.forMaker, { id: freshId('g'), workspace: now, principal: who.own })
  return now
})
const start = Effect.fn('start')(function* (
  tx: Transaction,
  id: string,
): Effect.fn.Return<Location | Refusal, DatabaseTrouble> {
  if (id.startsWith('f_')) {
    const its = yield* tx.one(folder.one, { id })
    return its === undefined || its.gone ? notThere() : { workspace: its.workspace_id, folder: its.id }
  }
  const its = yield* tx.one(workspace.one, { id }),
    no = needs(roleFrom(its?.role), 'viewer')
  return its === undefined || no !== undefined ? notThere() : { workspace: its.id, folder: null }
})
export const folderNamed = Effect.fn('folderNamed')(function* (
  tx: Transaction,
  { workspace: at, folder: parent }: Location,
  name: string,
  makeFor: string,
): Effect.fn.Return<{ readonly id: string; readonly made: string | undefined }, DatabaseTrouble> {
  const which = { workspace: at, parent, name },
    there = yield* tx.one(folder.named, which)
  if (there !== undefined) return { id: there.id, made: undefined }
  yield* tx.tell(folders.hold, { workspace: at })
  const since = yield* tx.one(folder.named, which)
  if (since !== undefined) return { id: since.id, made: undefined }
  const id = freshId('f'),
    made = freshId('h')
  yield* tx.one(folders.addFolder, { workspace: at, id, name, in: parent, change: made, request: makeFor })
  return { id, made }
})
export const locate = Effect.fn('locate')(function* (
  tx: Transaction,
  who: Entered,
  text: string | undefined,
  makeFor: string | undefined,
): Effect.fn.Return<Location | Refusal, DatabaseTrouble> {
  const [first = '', ...path] = (text ?? '').split('/').filter((p) => p !== '')
  const from = first === '' ? { workspace: yield* myFiles(tx, who), folder: null } : yield* start(tx, first)
  if (isRefusal(from)) return from
  let at: string | null = from.folder
  for (const name of path) {
    const next: { readonly id: string } | undefined =
      makeFor === undefined
        ? yield* tx.one(folder.named, { workspace: from.workspace, parent: at, name })
        : yield* folderNamed(tx, { workspace: from.workspace, folder: at }, name, makeFor)
    if (next === undefined) {
      const there = (yield* tx.all(folder.within, { workspace: from.workspace, parent: at })).map((f) => f.name)
      return refuse(
        'not_found',
        `There is no folder "${name}" here. ${there.length === 0 ? 'There are no folders at all' : `There are: ${there.slice(0, 30).join(', ')}`}`,
      )
    }
    at = next.id
  }
  return { workspace: from.workspace, folder: at }
})
const reasons: Readonly<Record<string, readonly [string, string]>> = {
  not_found: ['not_found', 'There is nothing with this ID, or you may not open it'],
  not_allowed: ['not_allowed', 'This needs the role editor in the workspace'],
  changed_since: ['changed_since', 'Something in it has been moved, renamed or edited since. Look again'],
  not_empty: ['invalid', 'The folder is not empty'],
  too_deep: ['invalid', 'Folders go up to 10 levels deep'],
  inside_itself: ['invalid', 'A folder cannot be inside itself'],
  twice: ['invalid', 'The same item is named twice'],
  not_owner: ['not_allowed', 'You do not own every file in it'],
}
const sameName = 'There is a folder with this name already. Capital letters and accents make no difference'
const badName = 'A folder name has 1 to 100 characters, and no slash'
export const movingThings = <T, E>(go: () => Effect.Effect<T, E>): Effect.Effect<T | Refusal, E> =>
  Effect.suspend(go).pipe(
    Effect.catch((error): Effect.Effect<Refusal, E> => {
      if (error instanceof DoorShut) {
        const known = reasons[error.reason]
        if (known !== undefined)
          return Effect.succeed(refuse(known[0], error.names === '' ? known[1] : `${known[1]}: ${error.names}`))
      }
      if (error instanceof DatabaseError && error.constraint === 'one_name')
        return Effect.succeed(refuse('invalid', sameName))
      if (error instanceof DatabaseError && error.constraint === 'folder_name_check')
        return Effect.succeed(refuse('invalid', badName))
      return Effect.fail(error)
    }),
  )
