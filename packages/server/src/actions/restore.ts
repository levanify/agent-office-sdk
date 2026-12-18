import { actions, ChangeId, isRefusal, refuse, standing } from '@office/core'
import { movingThings } from '../access/location.ts'
import { needs, notThere } from '../access/roles.ts'
import { guardFor, save, someoneHolds } from '../artifacts/save.ts'
import type { Work } from '../artifacts/keeper.ts'
import { folder } from '../store/folder.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { confirmNumbers, placedLinks } from './confirm.ts'
import { authorOf } from './edit.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input { readonly id: string; readonly revision?: number | undefined; readonly baseRevision: number; readonly changeId: string }
async function outOfBin(work: Work, call: Call, workspace: string, id: string) {
  const change = freshId('h'), done = await movingThings(() => work.tx.one(folders.restore, { workspace, id, change, request: call.request }))
  if (isRefusal(done)) return done
  work.later(() => { call.desk.folderChanged(call.who.organisation_id, workspace) })
  return finished(change, undefined)
}
const finished = (change: string, revision: number | undefined): Answer => ({ body: { status: 'done', change, ...(revision === undefined ? {} : { revision }) }, did: { change, ...(revision === undefined ? {} : { revision }) } })
export const restore = (): Carried => carry(actions.restore, {
  wants: (input: Input) => (input.id.startsWith('a_') ? [{ artifact: input.id, branch: 'main', how: 'save' as const }] : []),
  run: async (work, call, input) => {
    if (input.id.startsWith('f_')) {
      const its = await work.tx.one(folder.one, { id: input.id })
      return its === undefined ? notThere() : its.gone ? outOfBin(work, call, its.workspace_id, its.id) : refuse('invalid', 'This folder is not in the bin')
    }
    const opened = work.file(input.id, 'main', 'save')
    if (isRefusal(opened)) return opened
    const { row, held, role } = opened
    if (row.gone) return input.revision === undefined ? outOfBin(work, call, row.workspace_id, row.id) : refuse('deleted', 'Bring the file back from the bin first, without "revision"')
    const no = needs(role, 'editor'), to = input.revision
    if (no !== undefined || role === undefined) return no ?? notThere()
    if (to === undefined) return refuse('invalid', 'This file is not in the bin. Name the "revision" to go back to')
    if (input.baseRevision !== held.revision) return refuse('changed_since', `The file is at version ${held.revision} now. Look at what has changed first`)
    if (to >= held.revision) return refuse('invalid', `The file is at version ${held.revision}. Name an earlier one`)
    if (held.revision - to > 5_000) return refuse('unsupported', 'This version is too far back. Make a copy of it with download instead')
    await work.reach(held, to)
    const back = held.after(to), still = [...standing(back)].reverse(), before = await placedLinks(work, row.id)
    const guard = guardFor(opened, role, (touches) => someoneHolds(held, touches, call.connection))
    const change = await save(work, opened, {
      author: authorOf(call), says: `Went back to version ${to}`, undoes: back.filter((c) => c.recorded.edits.length > 0).map((c) => ChangeId.parse(c.id)),
      make: (its, _context, settle) => its.file.accept(still.flatMap((c) => c.recorded.undo), settle, guard, 'undo', still.map((c) => c.recorded.resultsBefore)),
    })
    if (isRefusal(change)) return change
    return (await confirmNumbers(work, call, opened, before)) ?? finished(change.id, change.revision)
  },
  again: (_work, _call, _input, did) => Promise.resolve(finished(String(did['change']), typeof did['revision'] === 'number' ? did['revision'] : undefined)),
})
