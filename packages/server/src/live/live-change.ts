import { isRefusal, refuse, type Change, type FromBrowser, type Refusal } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import type { OpenFile } from '../artifacts/open-file.ts'
import { guardFor, save, someoneElse, someoneHolds } from '../artifacts/save.ts'
import { link } from '../store/link.ts'
import { request } from '../store/request.ts'
import { sent } from '../store/sent.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'

export interface Place { readonly artifact: string; readonly branch: string; readonly connection: string }
type Asked = Extract<FromBrowser, { readonly kind: 'change' }>
const marks = async (work: Work, id: string): Promise<ReadonlySet<string>> => new Set((await work.tx.all(link.into, { artifact: id })).map((l) => `${l.place} ${l.source_id} ${l.mark}`))

export async function saveLive(work: Work, at: Place, asked: Asked): Promise<{ readonly change: Change; readonly before: boolean; readonly file: OpenFile } | Refusal> {
  const { who } = work.asking, opened = work.file(at.artifact, at.branch, 'save')
  if (who === undefined || isRefusal(opened)) return isRefusal(opened) ? opened : notThere()
  const { role, held, row } = opened, no = needs(role, 'commenter')
  if (role === undefined || no !== undefined) return no ?? notThere()
  if (who.only_reads) return refuse('not_allowed', `${who.app_name} was connected for reading only`)
  if (row.gone) return refuse('deleted', 'This file is in the bin')
  if (!asked.changeId.startsWith(`${who.generation}-`)) return refuse('went_back', 'We went back to an earlier state since this was begun. Please load the file again')
  const print = printOfContent({ at: at.artifact, branch: at.branch, edits: asked.edits }), there = await work.tx.one(sent.one, { app: who.app, changeId: asked.changeId })
  if (there !== undefined) {
    const revision = Number(there.did['revision'])
    if (there.print !== print || !Number.isInteger(revision)) return refuse('invalid', 'This changeId was used for something else already')
    await work.reach(held, revision - 1)
    const change = held.changeAt(revision)
    return change === undefined ? refuse('deleted', 'This change is not there any more') : { change, before: true, file: held.file }
  }
  if (asked.base > held.revision) return refuse('changed_since', 'We went back to an earlier state since this was begun. Please load the file again')
  if (held.file.signedBy(asked.edits).some((by) => by !== who.person_id)) return refuse('not_allowed', 'This would be signed with the name of somebody else')
  await work.reach(held, asked.base)
  const before = await marks(work, row.id), inRequest = freshId('q')
  await work.tx.tell(request.add, { id: inRequest })
  const own = (c: Change): boolean => c.by === who.person_id && c.session.split(':')[0] === who.session_id
  const guard = guardFor(opened, role, (touches) => someoneHolds(held, touches, at.connection) ?? someoneElse(held, touches, asked.base, own))
  const change = await save(work, opened, { author: { via: 'web', connection: at.connection, request: inRequest, changeId: asked.changeId }, says: (asked.says ?? '').slice(0, 300), make: (its, _context, settle) => its.file.accept(asked.edits, settle, guard) })
  if (isRefusal(change)) return change
  if ([...await marks(work, row.id)].some((m) => !before.has(m))) return refuse('unsupported', 'A number of another file is placed with the action edit, not over the live connection')
  await work.tx.tell(sent.add, { app: who.app, changeId: asked.changeId, print, did: JSON.stringify({ change: change.id, file: row.id, branch: at.branch, revision: change.revision }) })
  return { change, before: false, file: held.file }
}
