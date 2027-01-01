import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { movingThings } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { artifact } from '../store/artifact.ts'
import { folder } from '../store/folder.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { answered, carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input {
  readonly id: string
  readonly changeId: string
}
interface Going {
  readonly workspace: string
  readonly stamps: readonly string[]
  readonly isFolder: boolean
}
const going = Effect.fn('going')(function* (work: Work, id: string): Effect.fn.Return<Going | Refusal, Trouble> {
  if (id.startsWith('f_')) {
    const its = yield* work.tx.one(folder.one, { id })
    if (its === undefined || its.gone) return notThere()
    const no = needs(roleFrom(its.role), 'editor')
    return (
      no ?? {
        workspace: its.workspace_id,
        stamps: (yield* work.tx.one(folders.stamps, { workspace: its.workspace_id, id }))?.stamps ?? [],
        isFolder: true,
      }
    )
  }
  const its = yield* work.tx.one(artifact.one, { id }),
    no = needs(roleFrom(its?.role), 'owner')
  if (its === undefined || no !== undefined) return no ?? notThere()
  if (its.gone) return refuse('deleted', 'This file is in the bin already')
  const stamp = (yield* work.tx.one(folders.stampOf, { id }))?.stamp
  return stamp === undefined ? notThere() : { workspace: its.workspace_id, stamps: [stamp], isFolder: false }
})
export const delete_ = (): Carried =>
  carry(actions.delete, {
    run: (work: Work, call: Call, input: Input) =>
      Effect.gen(function* () {
        const its = yield* going(work, input.id)
        if (isRefusal(its)) return its
        const items = yield* work.tx.all(folders.named, { ids: its.stamps.map((s) => s.split('@')[0] ?? '') })
        call.confirmations.ask({
          says: 'Move this to the bin, where it stays for 30 days',
          items: items.map((i) => ({ name: i.title, detail: i.type, files: i.type === 'folder' ? [] : [i.id] })),
          belongsTo: its.stamps,
          rests: [{ id: its.isFolder ? its.workspace : input.id, role: 'editor' }],
        })
        const change = freshId('h'),
          done = yield* movingThings(() =>
            work.tx.one(folders.bin, {
              workspace: its.workspace,
              approved: its.stamps,
              folder: its.isFolder,
              change,
              request: call.request,
            }),
          )
        if (isRefusal(done)) return done
        work.later(() => {
          call.desk.folderChanged(call.who.organisation_id, its.workspace)
          call.desk.accessChanged(call.who.organisation_id)
        })
        return finished(change)
      }),
  })
const finished = (change: string): Answer => answered({ status: 'done', change }, [])
