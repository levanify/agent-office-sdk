import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { roles } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { job } from '../store/job.ts'
import { link } from '../store/link.ts'
import { searchEntry } from '../store/search-entry.ts'
import { freshId } from '../store/together/transaction.ts'
import type { Opened, Work } from './keeper.ts'
import { printed, type PrintedEntry } from './workbench.ts'

const atOnce = 300
const soon = (work: Work, id: string): Effect.Effect<number, Trouble> =>
  work.tx.tell(job.care, { id: freshId('j'), what: 'refresh search', about: id, seconds: 1 })
export const searchAgain = Effect.fn('searchAgain')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<void, Trouble> {
  yield* work.tx.tell(artifact.notSearched, { id })
  yield* soon(work, id)
})
export const keepSearch = Effect.fn('keepSearch')(function* (
  work: Work,
  { held, row }: Opened,
): Effect.fn.Return<void, Trouble> {
  if ((yield* work.tx.all(link.into, { artifact: row.id })).some((l) => l.state === 'gone')) {
    yield* searchAgain(work, row.id)
    return
  }
  const there = yield* work.tx.one(searchEntry.count, { artifact: row.id, most: atOnce + 1 })
  if ((there?.n ?? 0) <= atOnce && row.searched_to >= 0)
    yield* firstEntries(work, row.id, held.revision, printed(held.file.searchEntries()))
  else yield* soon(work, row.id)
})
export const firstEntries = Effect.fn('firstEntries')(function* (
  work: Work,
  id: string,
  revision: number,
  entries: readonly PrintedEntry[],
): Effect.fn.Return<void, Trouble> {
  if (entries.length <= atOnce) yield* renewEntries(work, id, revision, entries)
  else yield* searchAgain(work, id)
})
export const renewEntries = Effect.fn('renewEntries')(function* (
  work: Work,
  id: string,
  revision: number,
  entries: readonly PrintedEntry[],
): Effect.fn.Return<void, Trouble> {
  if ((yield* work.tx.tell(artifact.searched, { id, revision })) === 0) return
  const now = new Map(entries.map((e) => [e.place, e])),
    before = new Map((yield* work.tx.all(searchEntry.prints, { artifact: id })).map((e) => [e.place, e.print]))
  const changed = [...now.values()].filter((e) => before.get(e.place) !== e.print),
    gone = [...before.keys()].filter((p) => !now.has(p))
  if (gone.length > 0) yield* work.tx.tell(searchEntry.remove, { artifact: id, places: gone })
  if (changed.length > 0)
    yield* work.tx.tell(searchEntry.put, {
      artifact: id,
      places: changed.map((e) => e.place),
      shown: changed.map((e) => e.shownAt),
      titles: changed.map((e) => e.title),
      texts: changed.map((e) => e.text),
      roles: changed.map((e) => roles.indexOf(e.role) + 1),
      prints: changed.map((e) => e.print),
    })
})
