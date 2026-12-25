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

export async function myFiles(tx: Transaction, who: Entered): Promise<string> {
  const there = await tx.one(workspace.mine, {})
  if (there !== undefined) return there.id
  const id = freshId('w')
  await tx.tell(workspace.add, { id, name: 'My files', personal: true, zone: 'UTC' })
  const now = (await tx.one(workspace.mine, {}))?.id ?? id
  await tx.tell(grant.forMaker, { id: freshId('g'), workspace: now, principal: who.own })
  return now
}
async function start(tx: Transaction, id: string): Promise<Location | Refusal> {
  if (id.startsWith('f_')) {
    const its = await tx.one(folder.one, { id })
    return its === undefined || its.gone ? notThere() : { workspace: its.workspace_id, folder: its.id }
  }
  const its = await tx.one(workspace.one, { id }),
    no = needs(roleFrom(its?.role), 'viewer')
  return its === undefined || no !== undefined ? notThere() : { workspace: its.id, folder: null }
}
export async function folderNamed(
  tx: Transaction,
  { workspace: at, folder: parent }: Location,
  name: string,
  makeFor: string,
): Promise<{ readonly id: string; readonly made: string | undefined }> {
  const which = { workspace: at, parent, name },
    there = await tx.one(folder.named, which)
  if (there !== undefined) return { id: there.id, made: undefined }
  await tx.tell(folders.hold, { workspace: at })
  const since = await tx.one(folder.named, which)
  if (since !== undefined) return { id: since.id, made: undefined }
  const id = freshId('f'),
    made = freshId('h')
  await tx.one(folders.addFolder, { workspace: at, id, name, in: parent, change: made, request: makeFor })
  return { id, made }
}
export async function locate(
  tx: Transaction,
  who: Entered,
  text: string | undefined,
  makeFor: string | undefined,
): Promise<Location | Refusal> {
  const [first = '', ...path] = (text ?? '').split('/').filter((p) => p !== '')
  const from = first === '' ? { workspace: await myFiles(tx, who), folder: null } : await start(tx, first)
  if (isRefusal(from)) return from
  let at: string | null = from.folder
  for (const name of path) {
    const next: { readonly id: string } | undefined =
      makeFor === undefined
        ? await tx.one(folder.named, { workspace: from.workspace, parent: at, name })
        : await folderNamed(tx, { workspace: from.workspace, folder: at }, name, makeFor)
    if (next === undefined) {
      const there = (await tx.all(folder.within, { workspace: from.workspace, parent: at })).map((f) => f.name)
      return refuse(
        'not_found',
        `There is no folder "${name}" here. ${there.length === 0 ? 'There are no folders at all' : `There are: ${there.slice(0, 30).join(', ')}`}`,
      )
    }
    at = next.id
  }
  return { workspace: from.workspace, folder: at }
}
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
export async function movingThings<T>(go: () => Promise<T>): Promise<T | Refusal> {
  try {
    return await go()
  } catch (error) {
    const known = error instanceof DoorShut ? reasons[error.reason] : undefined
    if (known !== undefined && error instanceof DoorShut)
      return refuse(known[0], error.names === '' ? known[1] : `${known[1]}: ${error.names}`)
    if (typeof error === 'object' && error !== null && 'constraint' in error) {
      if (error.constraint === 'one_name')
        return refuse(
          'invalid',
          'There is a folder with this name already. Capital letters and accents make no difference',
        )
      if (error.constraint === 'folder_name_check')
        return refuse('invalid', 'A folder name has 1 to 100 characters, and no slash')
    }
    throw error
  }
}
