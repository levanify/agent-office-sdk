import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { mayOpenDraft, notThere } from '../access/roles.ts'
import { existingParts } from '../artifacts/crossing.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { linksInside, withNewest } from '../artifacts/numbers-inside.ts'
import { freshen, save, someoneHolds } from '../artifacts/save.ts'
import { artifact } from '../store/artifact.ts'
import { draft, type DraftRow } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { request } from '../store/request.ts'
import { reviewItem } from '../store/review-item.ts'
import { freshId } from '../store/together/transaction.ts'
import { sharing } from '../store/together/sharing.ts'
import { addressToReview } from './address.ts'
import { confirmNumbers, endsSignature, placedLinks } from './confirm.ts'
import { authorOf } from './edit.ts'
import { answered, carry, type Answer, type Call, type Carried } from './handler.ts'
import { confirmedIn, confirmParts } from './draft-links.ts'
import { agreedAt, compared, partsOf, reviewOf, type Part } from './reviewing.ts'
import { doneWith, knownBefore, type Moving } from './showing.ts'

interface Input {
  readonly review?: string | undefined
  readonly id: string
  readonly draft: string
  readonly baseRevision: number
  readonly close: boolean
  readonly changeId: string
}
export const merge = (): Carried =>
  carry(actions.merge, {
    wants: (input: Input) => [{ artifact: input.id, branch: 'main', how: 'save' as const }],
    run: (work, call, input) =>
      Effect.gen(function* () {
        const opened = yield* work.file(input.id, 'main', 'save'),
          its = yield* work.tx.one(draft.one, { id: input.draft })
        if (isRefusal(opened)) return opened
        const no = mayOpenDraft(its, opened)
        if (no !== undefined || its === undefined) return no ?? notThere()
        if ((yield* work.tx.one(draftFile.one, { draft: its.id, artifact: input.id })) === undefined) return notThere()
        if (its.state === 'merged' || its.state === 'closed')
          return refuse('invalid', `This draft was ${its.state} already`)
        if (input.close) {
          yield* work.tx.tell(draft.put, { id: its.id, state: 'closed' })
          return finished({ status: 'closed' })
        }
        if (input.baseRevision > opened.held.revision)
          return refuse('invalid', `The file is at version ${opened.held.revision}`)
        const parts = yield* partsOf(work, its)
        if (isRefusal(parts)) return parts
        if (input.review !== undefined) {
          const versions = parts.parts.filter(isMine).map(({ main, branch }) => ({
            id: main.row.id,
            revision: branch.held.revision,
            fileRevision: main.held.revision,
          }))
          if (input.review !== reviewOf(its.id, versions))
            return refuse('changed_since', 'A file in the draft changed. Review the current versions before merging')
        }
        return yield* parts.isWhole
          ? mergeAll(work, call, its, parts.parts, input)
          : agreed(work, call, its, parts.parts, input)
      }),
  })
const waitsFor = {
  others:
    'You agreed to your part. This draft also changes another file that you cannot open or may not edit. Everything is saved together when somebody who may edit that file agrees too',
  source:
    'You agreed to your part. The draft shows a number that has to be confirmed by somebody who may open the file that it comes from. Everything is saved together when they merge it',
} as const
const isMine = ({ main }: Part): boolean => main.agreed === undefined
const reviewed = (call: Call, { id, draft: its }: Input, notes: readonly string[] = []): Answer =>
  answered(
    {
      status: 'needs_review',
      reviewUrl: addressToReview(call.desk.origin, id, its),
      ...(notes.length === 0 ? {} : { notes }),
    },
    [{ id, draft: its, role: 'editor' }],
  )
const agrees = Effect.fn('agrees')(function* (
  work: Work,
  call: Call,
  its: DraftRow,
  parts: readonly Part[],
  input: Input,
  waits: string,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  if (call.who.kind !== 'web')
    return refuse(
      'not_allowed',
      'This draft also changes another file that you cannot open or may not edit, so a person agrees to their part on our own page',
    )
  for (const { main, branch } of parts.filter(isMine))
    yield* work.tx.tell(reviewItem.agree, {
      id: freshId('i'),
      draft: its.id,
      artifact: main.row.id,
      based: agreedAt(branch.held.revision),
    })
  return reviewed(call, input, [waits])
})
const agreed = Effect.fn('agreed')(function* (
  work: Work,
  call: Call,
  its: DraftRow,
  parts: readonly Part[],
  input: Input,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const review = yield* compared(work, call, its, parts)
  if (isRefusal(review)) return review
  const { open, toReview } = review
  const no = open > 0 || its.state !== 'review' ? yield* toReview() : undefined
  return no ?? (open > 0 ? reviewed(call, input) : yield* agrees(work, call, its, parts, input, waitsFor.others))
})
const mergeAll = Effect.fn('mergeAll')(function* (
  work: Work,
  call: Call,
  its: DraftRow,
  parts: readonly Part[],
  input: Input,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  for (const part of parts) yield* freshen(work, part.main, () => Effect.succeed(authorOf(call)))
  const review = yield* compared(work, call, its, parts)
  if (isRefusal(review)) return review
  const { open, going, decided, shown, toReview } = review,
    files = new Set(parts.map((p) => p.main.row.id))
  if (open > 0) return (yield* toReview()) ?? reviewed(call, input)
  if (!parts.every(isMine) && !(yield* mayConfirm(work, its, parts, shown)))
    return yield* agrees(work, call, its, parts, input, waitsFor.source)
  const several = parts.length > 1,
    together = several ? freshId('q') : call.request,
    done: { readonly id: string; readonly file: string; readonly revision: number; readonly goesIn: boolean }[] = [],
    moving: Moving[] = []
  if (several) yield* work.tx.tell(request.addClosed, { id: together })
  for (const part of parts) {
    const before = yield* placedLinks(work, part.main),
      edits = going.get(part.main.row.id) ?? [],
      inside = linksInside({ main: part.main.held, branch: part.branch.held }, files),
      chosen = decided.get(part.main.row.id) ?? [],
      goesIn = edits.length > 0
    if (!goesIn && chosen.length === 0) continue
    const had = yield* knownBefore(work, call, part.main),
      protectedBefore = existingParts(part.main)
    const change = yield* save(work, part.main, {
      author: { ...authorOf(call), via: 'merge', request: together, changeId: `${call.changeId}/${part.main.row.id}` },
      says: !goesIn
        ? `Kept the file, and took nothing from a draft${its.why === '' ? '' : `: ${its.why}`}`
        : its.why === ''
          ? 'Merged a draft'
          : its.why,
      decided: chosen,
      principal: part.principal,
      makesAgain: part.main.held.file.restrictions() !== undefined,
      judge: (touches) => someoneHolds(part.main.held, touches, call.connection),
      endsSignature: endsSignature(call),
      make: (held, context, settle) =>
        held.file.accept(
          withNewest(held, edits, inside, context, settle, part.principal).edits,
          settle,
          { principal: part.principal, allow: (touches) => someoneHolds(held, touches, call.connection) },
          'undo',
        ),
    })
    if (isRefusal(change)) return change
    if (!showsWhatWasReviewed(part.main, shown.get(part.main.row.id)))
      return refuse(
        'changed_since',
        'A number moved while this was merged, so nothing was saved. Merge again to see what it is now',
      )
    done.push({ id: change.id, file: part.main.row.id, revision: change.revision, goesIn })
    if (isMine(part)) moving.push({ opened: part.main, changes: [change], had })
    const protectedNow = yield* confirmParts(work, call, part.main, protectedBefore, 'merge')
    if (isRefusal(protectedNow)) return protectedNow
    const no = yield* confirmNumbers(work, call, part.main, before, confirmedIn(its, part.branch))
    if (no !== undefined) return no
  }
  const status = done.some((d) => d.goesIn) ? 'merged' : 'closed',
    [first] = done
  yield* work.tx.tell(draft.put, { id: its.id, state: status })
  if (first === undefined) return finished({ status })
  return yield* doneWith(work, moving, {
    status,
    change: several ? together : first.id,
    revision: done.find((d) => d.file === input.id)?.revision ?? input.baseRevision,
  })
})
const mayConfirm = Effect.fn('mayConfirm')(function* (
  work: Work,
  its: DraftRow,
  parts: readonly Part[],
  shown: ReadonlyMap<string, ReadonlyMap<string, string>>,
): Effect.fn.Return<boolean, Trouble> {
  for (const { main, branch } of parts) {
    const files = new Set(parts.map((p) => p.main.row.id)),
      had = new Set(main.held.file.links().map((l) => `${l.id} ${l.artifact} ${l.mark}`)),
      says = shown.get(main.row.id),
      wasConfirmed = confirmedIn(its, branch)
    for (const l of branch.held.file.links().filter((x) => !had.has(`${x.id} ${x.artifact} ${x.mark}`))) {
      const source = yield* work.tx.one(artifact.one, { id: l.artifact }),
        link = { ...l, shown: files.has(l.artifact) ? (says?.get(l.id) ?? l.shown) : l.shown }
      if (
        source?.role === null &&
        (yield* work.tx.all(sharing.cannotRead, { artifact: main.row.id, source: l.artifact, role: 1 })).some(
          (p) => !wasConfirmed(l.artifact, p.id, link),
        )
      )
        return false
    }
  }
  return true
})
const showsWhatWasReviewed = ({ held }: Opened, reviewed: ReadonlyMap<string, string> = new Map()): boolean => {
  const now = new Map(held.file.links().map((l) => [l.id, l.shown]))
  return [...reviewed].every(([id, shown]) => now.get(id) === shown)
}
const finished = (body: Answer['body']): Answer => answered(body, [])
