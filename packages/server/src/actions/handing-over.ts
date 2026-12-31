import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { mayOpenDraft, notThere, rankOf } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { draft, type DraftRow } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { cannotTell, reviewItem } from '../store/review-item.ts'
import { sharing } from '../store/together/sharing.ts'

export interface Handover {
  readonly person: string
  readonly by: string
  readonly at: string
}
export interface UnderReview {
  readonly its: DraftRow
  readonly open: readonly string[]
  readonly isWhole: boolean
}

export const underReview = Effect.fn('underReview')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<UnderReview | Refusal, Trouble> {
  const its = yield* work.tx.one(draft.one, { id }),
    files = yield* work.tx.all(draftFile.of, { draft: id }),
    open: string[] = []
  if (its === undefined) return notThere()
  for (const { artifact_id: file } of files) {
    const about = yield* work.about(file)
    if (!isRefusal(about) && mayOpenDraft(its, about) === undefined) open.push(file)
  }
  return open.length === 0 ? notThere() : { its, open, isWhole: open.length === files.length }
})
export const handoverOf = Effect.fn('handoverOf')(function* (
  work: Work,
  its: DraftRow,
): Effect.fn.Return<Handover | undefined, Trouble> {
  const { handed_by: person, handed_at: at } = its
  if (person === null || at === null) return undefined
  let by = ''
  for (const { artifact_id: artifact } of yield* work.tx.all(draftFile.of, { draft: its.id })) {
    const giver = (yield* work.tx.all(sharing.readers, { artifact })).find((r) => r.id === person)
    if (giver === undefined || giver.role < rankOf('editor')) return undefined
    by = giver.name
  }
  return { person, by, at: at.toISOString() }
})
export const whoDecides = Effect.fn('whoDecides')(function* (
  work: Work,
  id: string,
  choice: string,
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const found = yield* underReview(work, id)
  if (isRefusal(found)) return found
  const { its, isWhole } = found
  if (its.state !== 'review') return refuse('invalid', 'This draft is not under review')
  if (choice === 'person') {
    yield* work.tx.tell(draft.takeBack, { id })
    return undefined
  }
  if (choice !== 'agent')
    return refuse(
      'invalid',
      'For a whole review, the choice is "agent" to let an agent decide, or "person" to take that back',
    )
  if (!isWhole)
    return refuse(
      'not_allowed',
      'This draft also changes another file that you may not edit, so you cannot hand it over',
    )
  yield* work.tx.tell(draft.handOver, { id })
  yield* work.tx.tell(reviewItem.askAgain, { draft: id, choice: cannotTell })
  return undefined
})
