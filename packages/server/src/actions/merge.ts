import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { mayOpenDraft, notThere } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { save, someoneHolds } from '../artifacts/save.ts'
import { draft, type DraftRow } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { request } from '../store/request.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressToReview } from './address.ts'
import { confirmNumbers, placedLinks } from './confirm.ts'
import { authorOf } from './edit.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { compared, partsOf, type Part } from './reviewing.ts'

interface Input { readonly id: string; readonly draft: string; readonly baseRevision: number; readonly close: boolean; readonly changeId: string }
export const merge = (): Carried => carry(actions.merge, {
  wants: (input: Input) => [{ artifact: input.id, branch: 'main', how: 'save' as const }],
  run: async (work, call, input) => {
    const opened = work.file(input.id, 'main', 'save'), its = await work.tx.one(draft.one, { id: input.draft })
    if (isRefusal(opened)) return opened
    const no = mayOpenDraft(its, opened)
    if (no !== undefined || its === undefined) return no ?? notThere()
    if (await work.tx.one(draftFile.one, { draft: its.id, artifact: input.id }) === undefined) return notThere()
    if (its.state === 'merged' || its.state === 'closed') return refuse('invalid', `This draft was ${its.state} already`)
    if (input.close) {
      await work.tx.tell(draft.put, { id: its.id, state: 'closed' })
      return finished({ status: 'closed' })
    }
    if (input.baseRevision > opened.held.revision) return refuse('invalid', `The file is at version ${opened.held.revision}`)
    const parts = await partsOf(work, its)
    if (isRefusal(parts)) return parts
    return mergeAll(work, call, its, parts, input)
  },
  again: (_work, call, input, did) => Promise.resolve(did['status'] === 'needs_review' ? { body: { status: 'needs_review', reviewUrl: addressToReview(call.desk.origin, input.id, input.draft) } } : { body: { ...did } }),
})
async function mergeAll(work: Work, call: Call, its: DraftRow, parts: readonly Part[], input: Input): Promise<Answer | Refusal> {
  const { open, going, decided, toReview } = await compared(work, call, its, parts)
  if (open > 0) return await toReview() ?? { body: { status: 'needs_review', reviewUrl: addressToReview(call.desk.origin, input.id, its.id) }, did: { status: 'needs_review' } }
  const several = parts.length > 1, together = several ? freshId('q') : call.request, done: { readonly id: string; readonly file: string; readonly revision: number }[] = []
  if (several) await work.tx.tell(request.addClosed, { id: together })
  for (const part of parts) {
    const before = await placedLinks(work, part.main.row.id), edits = going.get(part.main.row.id) ?? []
    if (edits.length === 0) continue
    const change = await save(work, part.main, {
      author: { ...authorOf(call), via: 'merge', request: together, changeId: `${call.changeId}/${part.main.row.id}` }, says: its.why === '' ? 'Merged a draft' : its.why, decided: decided.get(part.main.row.id) ?? [],
      make: (held, _context, settle) => held.file.accept(edits, settle, { allow: (touches) => someoneHolds(held, touches, call.connection) }, 'undo'),
    })
    if (isRefusal(change)) return change
    done.push({ id: change.id, file: part.main.row.id, revision: change.revision })
    const no = await confirmNumbers(work, call, part.main, before)
    if (no !== undefined) return no
  }
  await work.tx.tell(draft.put, { id: its.id, state: 'merged' })
  const [first] = done
  if (first === undefined) { await work.tx.tell(draft.put, { id: its.id, state: 'closed' }); return finished({ status: 'closed' }) }
  return finished({ status: 'merged', change: several ? together : first.id, revision: done.find((d) => d.file === input.id)?.revision ?? input.baseRevision })
}
const finished = (body: { readonly [field: string]: unknown }): Answer => ({ body, did: body })
