import { roles } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { job } from '../store/job.ts'
import { link } from '../store/link.ts'
import { searchEntry } from '../store/search-entry.ts'
import { freshId } from '../store/together/transaction.ts'
import type { Opened, Work } from './keeper.ts'
import { printed, type PrintedEntry } from './workbench.ts'

const atOnce = 300
const soon = (work: Work, id: string): Promise<number> => work.tx.tell(job.care, { id: freshId('j'), what: 'refresh search', about: id, seconds: 1 })
export async function searchAgain(work: Work, id: string): Promise<void> { await work.tx.tell(artifact.notSearched, { id }); await soon(work, id) }
export async function keepSearch(work: Work, { held, row }: Opened): Promise<void> {
  if ((await work.tx.all(link.into, { artifact: row.id })).some((l) => l.state === 'gone')) { await searchAgain(work, row.id); return }
  const there = await work.tx.one(searchEntry.count, { artifact: row.id, most: atOnce + 1 })
  if ((there?.n ?? 0) <= atOnce && row.searched_to >= 0) await firstEntries(work, row.id, held.revision, printed(held.file.searchEntries())); else await soon(work, row.id)
}
export async function firstEntries(work: Work, id: string, revision: number, entries: readonly PrintedEntry[]): Promise<void> {
  if (entries.length <= atOnce) await renewEntries(work, id, revision, entries); else await searchAgain(work, id)
}
export async function renewEntries(work: Work, id: string, revision: number, entries: readonly PrintedEntry[]): Promise<void> {
  if (await work.tx.tell(artifact.searched, { id, revision }) === 0) return
  const now = new Map(entries.map((e) => [e.place, e])), before = new Map((await work.tx.all(searchEntry.prints, { artifact: id })).map((e) => [e.place, e.print]))
  const changed = [...now.values()].filter((e) => before.get(e.place) !== e.print), gone = [...before.keys()].filter((p) => !now.has(p))
  if (gone.length > 0) await work.tx.tell(searchEntry.remove, { artifact: id, places: gone })
  if (changed.length > 0) await work.tx.tell(searchEntry.put, {
    artifact: id, places: changed.map((e) => e.place), shown: changed.map((e) => e.shownAt), titles: changed.map((e) => e.title), texts: changed.map((e) => e.text), roles: changed.map((e) => roles.indexOf(e.role) + 1), prints: changed.map((e) => e.print),
  })
}
