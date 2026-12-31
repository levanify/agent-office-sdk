import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, placeFrom, type Refusal } from '@office/core'
import { saysTheSame } from '@office/draw'
import { link } from '../store/link.ts'
import { job } from '../store/job.ts'
import { freshId } from '../store/together/transaction.ts'
import { searchAgain } from './entries.ts'
import type { PlacedLink } from './served-type.ts'
import type { Opened, Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import { trailOf } from './trails.ts'

export const keepLinks = Effect.fn('keepLinks')(function* (
  work: Work,
  opened: Opened,
): Effect.fn.Return<void, Trouble> {
  yield* writeLinks(work, opened.row.id, opened.held.file.links())
})
export const writeLinks = Effect.fn('writeLinks')(function* (
  work: Work,
  id: string,
  now: readonly PlacedLink[],
): Effect.fn.Return<void, Trouble> {
  const ids = new Set(now.map((l) => l.id)),
    before = yield* work.tx.all(link.into, { artifact: id }),
    there = new Map(before.map((l) => [l.link_id, l]))
  for (const l of now)
    if (isNew(l, there.get(l.id)))
      yield* work.tx.tell(link.put, {
        artifact: id,
        id: l.id,
        source: l.artifact,
        address: l.address,
        sourcePlace: l.sourcePlace,
        revision: l.revision,
        mark: l.mark,
      })
  const gone = before.map((l) => l.link_id).filter((x) => !ids.has(x))
  if (gone.length > 0) yield* work.tx.tell(link.remove, { artifact: id, ids: gone })
  if ((yield* work.tx.all(link.from, { source: id })).length > 0)
    yield* work.tx.tell(job.care, { id: freshId('j'), what: 'refresh links', about: id, seconds: 0 })
})
const isNew = (
  now: PlacedLink,
  before:
    | {
        readonly source_id: string
        readonly source_place: string
        readonly mark: string
        readonly source_revision: number
      }
    | undefined,
): boolean =>
  before === undefined ||
  before.source_id !== now.artifact ||
  before.source_place !== now.sourcePlace ||
  before.mark !== now.mark ||
  before.source_revision !== now.revision

export const checkLinks = Effect.fn('checkLinks')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const all = yield* work.tx.all(link.from, { source: id }),
    source = yield* work.about(id),
    isThere = !isRefusal(source) && !source.row.gone
  if (all.length === 0) return undefined
  const trail = isThere ? yield* trailOf(work, source, Math.min(...all.map((l) => l.source_revision))) : undefined
  const places = new Map(
    all.flatMap((l) => {
      const at = trail?.follow(placeFrom(l.source_place), l.source_revision)
      return at === undefined ? [] : [[l, at] as const]
    }),
  )
  const read = isThere
    ? yield* work.apart('marks', id, () =>
        Effect.gen(function* () {
          const of = yield* paperOf(work, source)
          return { takes: { of, places: [...new Set(places.values())] }, revision: of.revision }
        }),
      )
    : undefined
  if (isRefusal(read)) return read
  const showsAnew = new Set<string>()
  for (const l of all) {
    const now = read?.made[places.get(l) ?? ''],
      state = now === undefined || now.isEmpty ? 'gone' : saysTheSame(l.mark, now.mark) ? 'current' : 'changed',
      address = now?.at ?? l.address,
      revision = read?.revision ?? l.checked_to
    if (l.state !== state || l.checked_to !== revision || l.address !== address)
      yield* work.tx.tell(link.checked, {
        artifact: l.artifact_id,
        id: l.link_id,
        source: id,
        state,
        address,
        revision,
        mark: l.mark,
      })
    if ((l.state === 'gone') !== (state === 'gone')) showsAnew.add(l.artifact_id)
  }
  for (const dependent of showsAnew) yield* searchAgain(work, dependent)
  return undefined
})
