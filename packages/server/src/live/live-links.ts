import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { saysTheSame } from '@office/draw'
import { unconfirmed } from '../artifacts/crossing.ts'
import { NeedMore, type Opened, type Work } from '../artifacts/keeper.ts'
import type { PlacedLink } from '../artifacts/served-type.ts'
import { trailOf } from '../artifacts/trails.ts'

const numberOf = (l: PlacedLink): string => JSON.stringify([l.artifact, l.sourcePlace, l.revision, l.mark, l.shown])
const closed = (l: PlacedLink): Refusal =>
  refuse('not_allowed', `The number at ${l.shownAt} comes from a file that you cannot open`)

export const checkNewLinks = Effect.fn('checkNewLinks')(function* (
  work: Work,
  opened: Opened,
  before: readonly PlacedLink[],
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const were = new Map(before.map((l) => [l.id, l.shown])),
    there = new Set(before.map(numberOf)),
    fresh = opened.held.file.links().filter((l) => !there.has(numberOf(l)))
  if (fresh.length === 0) return undefined
  const unread = [...new Set(fresh.map((l) => l.artifact))].filter(
    (id) => work.there(id) === undefined && !work.asked(id),
  )
  if (unread.length > 0)
    return yield* new NeedMore({ wanted: unread.map((artifact) => ({ artifact, branch: 'main', how: 'source' })) })
  for (const l of fresh) {
    const source = yield* work.opened(l.artifact)
    if (source?.role === undefined || source.row.gone) return closed(l)
    const at = (yield* trailOf(work, source, l.revision)).follow(l.sourcePlace, l.revision),
      value = at === undefined ? undefined : source.held.file.valueAt(at)
    if (value === undefined || !saysTheSame(l.mark, value.mark))
      return refuse(
        'changed_since',
        `The number at ${l.shownAt} is not what "${source.row.title}" says now. Link it again`,
      )
    if (value.rows.length !== 1 || value.shown[0]?.length !== 1 || value.shown[0][0] !== l.shown || value.old)
      return refuse(
        'unsupported',
        `The number at ${l.shownAt} cannot be compared with "${source.row.title}" here. Link it again`,
      )
  }
  if (opened.draft !== undefined) return undefined
  const unseen = yield* unconfirmed(work, opened, new Map(fresh.map((l) => [l.id, were.get(l.id)])))
  return isRefusal(unseen)
    ? unseen
    : unseen[0] === undefined
      ? undefined
      : refuse(
          'not_allowed',
          `${unseen[0].name}. ${unseen[0].detail}. Link it again, and you will be asked to confirm that`,
        )
})
