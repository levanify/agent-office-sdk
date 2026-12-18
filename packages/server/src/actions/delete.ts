import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { movingThings } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { artifact } from '../store/artifact.ts'
import { folder } from '../store/folder.ts'
import { job } from '../store/job.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { askPerson } from './confirm.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input { readonly id: string; readonly changeId: string }
interface Going { readonly workspace: string; readonly stamps: readonly string[]; readonly isFolder: boolean }
async function going(work: Work, id: string): Promise<Going | Refusal> {
  if (id.startsWith('f_')) {
    const its = await work.tx.one(folder.one, { id })
    if (its === undefined || its.gone) return notThere()
    const no = needs(roleFrom(its.role), 'editor')
    return no ?? { workspace: its.workspace_id, stamps: (await work.tx.one(folders.stamps, { workspace: its.workspace_id, id }))?.stamps ?? [], isFolder: true }
  }
  const its = await work.tx.one(artifact.one, { id }), no = needs(roleFrom(its?.role), 'owner')
  if (its === undefined || no !== undefined) return no ?? notThere()
  if (its.gone) return refuse('deleted', 'This file is in the bin already')
  const stamp = (await work.tx.one(folders.stampOf, { id }))?.stamp
  return stamp === undefined ? notThere() : { workspace: its.workspace_id, stamps: [stamp], isFolder: false }
}
export const delete_ = (): Carried => carry(actions.delete, {
  run: async (work: Work, call: Call, input: Input) => {
    const its = await going(work, input.id)
    if (isRefusal(its)) return its
    const items = await work.tx.all(folders.named, { ids: its.stamps.map((s) => s.split('@')[0] ?? '') })
    askPerson(call, 'Move this to the bin, where it stays for 30 days', items.map((i) => ({ name: i.title, detail: i.type })), its.stamps)
    const change = freshId('h'), done = await movingThings(() => work.tx.one(folders.bin, { workspace: its.workspace, approved: its.stamps, folder: its.isFolder, change, request: call.request }))
    if (isRefusal(done)) return done
    await work.tx.tell(job.care, { id: freshId('j'), what: 'empty the bin', about: '', seconds: 30 * 86_400 })
    work.later(() => { call.desk.folderChanged(call.who.organisation_id, its.workspace); call.desk.accessChanged(call.who.organisation_id) })
    return finished(change)
  },
  again: (_work, _call, _input, did) => Promise.resolve(finished(String(did['change']))),
})
const finished = (change: string): Answer => ({ body: { status: 'done', change }, did: { change } })
