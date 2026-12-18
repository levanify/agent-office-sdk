import { roles } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { job } from '../store/job.ts'
import { searchEntry } from '../store/search-entry.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import type { Opened, Work } from './keeper.ts'

const atOnce = 300
export async function keepSearch(work: Work, opened: Opened): Promise<void> {
  if (opened.held.prints !== undefined && opened.held.prints.size <= atOnce || opened.held.revision === 0) await renewEntries(work, opened)
  else await work.tx.tell(job.care, { id: freshId('j'), what: 'refresh search', about: opened.row.id, seconds: 1 })
}
export async function renewEntries(work: Work, opened: Opened): Promise<void> {
  const { held, row } = opened, now = new Map(held.file.searchEntries().map((e) => [e.place, { ...e, print: printOfContent(e) }]))
  const before = new Map((await work.tx.all(searchEntry.prints, { artifact: row.id })).map((e) => [e.place, e.print]))
  const changed = [...now.values()].filter((e) => before.get(e.place) !== e.print), gone = [...before.keys()].filter((p) => !now.has(p))
  if (gone.length > 0) await work.tx.tell(searchEntry.remove, { artifact: row.id, places: gone })
  if (changed.length > 0) await work.tx.tell(searchEntry.put, {
    artifact: row.id, places: changed.map((e) => e.place), shown: changed.map((e) => e.shownAt), titles: changed.map((e) => e.title), texts: changed.map((e) => e.text), roles: changed.map((e) => roles.indexOf(e.role) + 1), prints: changed.map((e) => e.print),
  })
  await work.tx.tell(artifact.searched, { id: row.id, revision: held.revision })
  work.later(() => { held.printed(new Map([...now].map(([place, e]) => [place, e.print]))) })
}
