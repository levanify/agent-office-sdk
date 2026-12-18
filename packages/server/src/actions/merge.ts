import { actions, isRefusal, refuse, type Refusal, type StoredEdit } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { tryMerge, type Item } from '../artifacts/merging.ts'
import { save, someoneHolds } from '../artifacts/save.ts'
import { draft, type DraftRow } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { reviewItem, type ReviewItem } from '../store/review-item.ts'
import { request } from '../store/request.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressToReview } from './address.ts'
import { confirmNumbers, placedLinks } from './confirm.ts'
import { authorOf, mayOpenDraft } from './edit.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { draftLinks } from './draft-links.ts'

interface Input { readonly id: string; readonly draft: string; readonly baseRevision: number; readonly close: boolean; readonly changeId: string }
interface Part { readonly main: Opened; readonly branch: Opened }

async function partsOf(work: Work, its: DraftRow): Promise<readonly Part[] | Refusal> {
  const parts: Part[] = []
  for (const { artifact_id: id } of await work.tx.all(draftFile.of, { draft: its.id })) {
    const main = work.file(id, 'main', 'save'), branch = work.file(id, its.id, 'save')
    if (isRefusal(main)) return refuse('not_allowed', 'This draft also changes another file that you cannot open')
    if (isRefusal(branch)) return branch
    const no = needs(main.role, 'editor')
    if (no !== undefined) return no
    if (main.row.gone) return refuse('deleted', `"${main.row.title}" is in the bin`)
    await work.reach(main.held, branch.draft?.began_at ?? 0)
    await work.reach(branch.held, 0)
    parts.push({ main, branch })
  }
  const needsFirst = new Map(parts.map((p) => [p.main.row.id, new Set(p.branch.held.file.links().map((l) => String(l.artifact)))])), out: Part[] = []
  while (out.length < parts.length) {
    const next = parts.find((p) => !out.includes(p) && parts.every((q) => q === p || out.includes(q) || needsFirst.get(p.main.row.id)?.has(q.main.row.id) !== true))
    if (next === undefined) return refuse('unsupported', `These files show each other's numbers in a circle: ${parts.filter((p) => !out.includes(p)).map((p) => p.main.row.title).join(', ')}`)
    out.push(next)
  }
  return out
}
const choicesOf = (kept: readonly ReviewItem[], file: string): ReadonlyMap<string, ReviewItem> => new Map(kept.filter((k) => k.artifact_id === file).map((k) => [k.place, k]))
async function review(work: Work, its: DraftRow, items: readonly (Item & { readonly file: string })[], kept: readonly ReviewItem[]): Promise<void> {
  const keep: string[] = []
  for (const i of items) {
    const id = kept.find((k) => k.artifact_id === i.file && k.place === i.place)?.id ?? freshId('i')
    keep.push(id)
    await work.tx.tell(reviewItem.put, { id, draft: its.id, artifact: i.file, place: i.place, shown: i.shownAt, why: i.why, main: JSON.stringify(i.main ?? null), proposed: JSON.stringify(i.proposed ?? null), based: i.based })
  }
  await work.tx.tell(reviewItem.remove, { draft: its.id, keep })
  await work.tx.tell(draft.put, { id: its.id, state: 'review' })
}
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
  const kept = await work.tx.all(reviewItem.of, { draft: its.id }), items: (Item & { readonly file: string })[] = [], going = new Map<string, readonly StoredEdit[]>()
  for (const part of parts) {
    const choices = choicesOf(kept, part.main.row.id), found = await tryMerge(work, part.main, part.branch, choices, (relied) => call.desk.looks.changed(work, relied, 50))
    going.set(part.main.row.id, found.edits)
    items.push(...found.items.map((i) => ({ ...i, file: part.main.row.id })))
  }
  const open = items.filter((i) => i.choice === undefined)
  if (open.length > 0) {
    for (const part of parts) { const no = await draftLinks(work, call, part.main, part.branch); if (no !== undefined) return no }
    await review(work, its, items, kept)
    return { body: { status: 'needs_review', reviewUrl: addressToReview(call.desk.origin, input.id, its.id) }, did: { status: 'needs_review' } }
  }
  const several = parts.length > 1, together = several ? freshId('q') : call.request, done: { readonly id: string; readonly file: string; readonly revision: number }[] = []
  if (several) await work.tx.tell(request.addClosed, { id: together })
  for (const part of parts) {
    const before = await placedLinks(work, part.main.row.id), edits = going.get(part.main.row.id) ?? []
    if (edits.length === 0) continue
    const change = await save(work, part.main, {
      author: { ...authorOf(call), via: 'merge', request: together, changeId: `${call.changeId}/${part.main.row.id}` }, says: its.why === '' ? 'Merged a draft' : its.why,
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
