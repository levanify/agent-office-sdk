import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Change, type FromBrowser, type Refusal, type Touch } from '@office/core'
import { mayChangeDraft, needs, notThere } from '../access/roles.ts'
import type { Arrival } from '../access/right-to-change.ts'
import { principalFor } from '../artifacts/edit-principal.ts'
import type { Work } from '../artifacts/keeper.ts'
import type { OpenFile } from '../artifacts/open-file.ts'
import { claim, guardFor, save, someoneElse, someoneHolds } from '../artifacts/save.ts'
import { draft } from '../store/draft.ts'
import { request } from '../store/request.ts'
import { sent } from '../store/sent.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import { checkNewLinks } from './live-links.ts'

export interface Place {
  readonly artifact: string
  readonly branch: string
  readonly connection: string
}
type Asked = Extract<FromBrowser, { readonly kind: 'change' }>

export const saveLive = Effect.fn('saveLive')(function* (
  work: Work,
  at: Place,
  asked: Asked,
  arrival: Arrival,
): Effect.fn.Return<{ readonly change: Change; readonly before: boolean; readonly file: OpenFile } | Refusal, Trouble> {
  const { who } = work.asking,
    opened = yield* work.file(at.artifact, at.branch, 'save')
  if (who === undefined || isRefusal(opened)) return isRefusal(opened) ? opened : notThere()
  const { role, held, row } = opened,
    no = needs(role, 'commenter')
  if (role === undefined || no !== undefined) return no ?? notThere()
  if (who.only_reads) return refuse('not_allowed', `${who.app_name} was connected for reading only`)
  if (who.kind !== 'web')
    return refuse(
      'not_allowed',
      `${who.app_name} changes files with the action edit, where history tells its changes from those of a person`,
    )
  const its = at.branch === 'main' ? undefined : yield* work.tx.one(draft.one, { id: at.branch }),
    shut = its === undefined ? undefined : mayChangeDraft(its)
  if (shut !== undefined) return shut
  if (row.gone) return refuse('deleted', 'This file is in the bin')
  if (!asked.changeId.startsWith(`${who.generation}-`))
    return refuse('went_back', 'We went back to an earlier state since this was begun. Please load the file again')
  const print = printOfContent({ at: at.artifact, branch: at.branch, edits: asked.edits }),
    there = yield* work.tx.one(sent.one, { app: who.app, changeId: asked.changeId })
  if (there !== undefined) {
    const revision = Number(there.did['revision'])
    if (there.print !== print || !Number.isInteger(revision))
      return refuse('invalid', 'This changeId was used for something else already')
    yield* work.reach(held, revision - 1)
    const change = held.changeAt(revision)
    return change === undefined
      ? refuse('deleted', 'This change is not there any more')
      : { change, before: true, file: held.file }
  }
  const ended = work.world.right.refusal(arrival, who)
  if (ended !== undefined) return ended
  if (asked.baseRevision > held.revision)
    return refuse('changed_since', 'We went back to an earlier state since this was begun. Please load the file again')
  if (held.file.signedBy(asked.edits).some((by) => by !== who.person_id))
    return refuse('not_allowed', 'This would be signed with the name of somebody else')
  const manages = asked.edits.some(({ edit }) => opened.type.edits.some((e) => e.name === edit && e.role === 'owner'))
  const actor = yield* principalFor(work, role, 'web', manages, opened)
  if (isRefusal(actor)) return actor
  const taken = yield* claim(work, opened)
  if (taken !== undefined) return taken
  yield* work.reach(held, asked.baseRevision)
  const before = held.file.links(),
    inRequest = freshId('q')
  yield* work.tx.tell(request.add, { id: inRequest })
  const own = (c: Change): boolean => c.session === at.connection
  const judge = (touches: readonly Touch[]): Refusal | undefined =>
      someoneHolds(held, touches, at.connection) ?? someoneElse(held, touches, asked.baseRevision, own),
    guard = { ...actor, ...guardFor(opened, role, judge) }
  const change = yield* save(work, opened, {
    author: { via: 'web', connection: at.connection, request: inRequest, changeId: asked.changeId },
    says: (asked.says ?? '').slice(0, 300),
    judge,
    principal: guard.principal,
    makesAgain: manages,
    endsSignature: () =>
      refuse(
        'not_allowed',
        'This file is digitally signed, and a change ends the signature. A person has to agree to that first',
      ),
    make: (its, _context, settle) => its.file.accept(asked.edits, settle, guard),
  })
  if (isRefusal(change)) return change
  const wrong = yield* checkNewLinks(work, opened, before)
  if (wrong !== undefined) return wrong
  if (its !== undefined) yield* work.tx.tell(draft.put, { id: its.id, state: 'private' })
  yield* work.tx.tell(sent.add, {
    app: who.app,
    changeId: asked.changeId,
    request: inRequest,
    print,
    did: JSON.stringify({ change: change.id, file: row.id, branch: at.branch, revision: change.revision }),
  })
  return { change, before: false, file: held.file }
})
