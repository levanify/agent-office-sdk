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
import { doneBefore, doneWith, knownBefore, type Moving } from './showing.ts'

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
  again: (_work, call, input, did) => Promise.resolve(did['status'] === 'needs_review' ? { body: { status: 'needs_review', reviewUrl: addressToReview(call.desk.origin, input.id, input.draft) } } : doneBefore(did)),
})
async function mergeAll(work: Work, call: Call, its: DraftRow, parts: readonly Part[], input: Input): Promise<Answer | Refusal> {
  const { open, going, decided, toReview } = await compared(work, call, its, parts)
  if (open > 0) return await toReview() ?? { body: { status: 'needs_review', reviewUrl: addressToReview(call.desk.origin, input.id, its.id) }, did: { status: 'needs_review' } }
  const several = parts.length > 1, together = several ? freshId('q') : call.request, done: { readonly id: string; readonly file: string; readonly revision: number; readonly goesIn: boolean }[] = [], moving: Moving[] = []
  if (several) await work.tx.tell(request.addClosed, { id: together })
  for (const part of parts) {
    const before = await placedLinks(work, part.main.row.id), edits = going.get(part.main.row.id) ?? [], chosen = decided.get(part.main.row.id) ?? [], goesIn = edits.length > 0
    if (!goesIn && chosen.length === 0) continue
    const had = await knownBefore(work, call, part.main)
    const change = await save(work, part.main, {
      author: { ...authorOf(call), via: 'merge', request: together, changeId: `${call.changeId}/${part.main.row.id}` }, says: !goesIn ? `Kept the file, and took nothing from a draft${its.why === '' ? '' : `: ${its.why}`}` : its.why === '' ? 'Merged a draft' : its.why, decided: chosen,
      judge: (touches) => someoneHolds(part.main.held, touches, call.connection),
      make: (held, _context, settle) => held.file.accept(edits, settle, { allow: (touches) => someoneHolds(held, touches, call.connection) }, 'undo'),
    })
    if (isRefusal(change)) return change
    done.push({ id: change.id, file: part.main.row.id, revision: change.revision, goesIn })
    moving.push({ opened: part.main, changes: [change], had })
    const no = await confirmNumbers(work, call, part.main, before)
    if (no !== undefined) return no
  }
  const status = done.some((d) => d.goesIn) ? 'merged' : 'closed', [first] = done
  await work.tx.tell(draft.put, { id: its.id, state: status })
  if (first === undefined) return finished({ status })
  return doneWith(work, moving, { status, change: several ? together : first.id, revision: done.find((d) => d.file === input.id)?.revision ?? input.baseRevision }, {})
}
const finished = (body: Answer['body']): Answer => ({ body, did: { body } })
