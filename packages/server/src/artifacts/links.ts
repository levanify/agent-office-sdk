import { placeFrom } from '@office/core'
import { link } from '../store/link.ts'
import { job } from '../store/job.ts'
import { freshId } from '../store/together/transaction.ts'
import type { PlacedLink } from './served-type.ts'
import type { Opened, Work } from './keeper.ts'

export async function keepLinks(work: Work, opened: Opened): Promise<void> {
  const { row, held } = opened, now = held.file.links(), places = new Set<string>(now.map((l) => l.place))
  const before = await work.tx.all(link.into, { artifact: row.id }), there = new Map(before.map((l) => [l.place, l]))
  for (const l of now) if (isNew(l, there.get(l.place))) await work.tx.tell(link.put, { artifact: row.id, place: l.place, source: l.artifact, address: l.address, sourcePlace: l.sourcePlace, revision: l.revision, mark: l.mark })
  const gone = before.map((l) => l.place).filter((p) => !places.has(p))
  if (gone.length > 0) await work.tx.tell(link.remove, { artifact: row.id, places: gone })
  if ((await work.tx.all(link.from, { source: row.id })).length > 0) await work.tx.tell(job.care, { id: freshId('j'), what: 'refresh links', about: row.id, seconds: 0 })
}
const isNew = (now: PlacedLink, before: { readonly source_id: string; readonly source_place: string; readonly mark: string; readonly source_revision: number } | undefined): boolean =>
  before === undefined || before.source_id !== now.artifact || before.source_place !== now.sourcePlace || before.mark !== now.mark || before.source_revision !== now.revision

export async function checkLinks(work: Work, source: Opened | undefined, id: string): Promise<readonly string[]> {
  const told: string[] = []
  for (const l of await work.tx.all(link.from, { source: id })) {
    const mark = source === undefined || source.row.gone ? undefined : source.held.file.markOf(placeFrom(l.source_place)), state = mark === undefined ? 'gone' : mark === l.mark ? 'current' : 'changed'
    const revision = source?.held.revision ?? l.checked_to
    if (l.state === state && l.checked_to === revision) continue
    await work.tx.tell(link.checked, { artifact: l.artifact_id, place: l.place, source: id, state, revision, mark: l.mark })
    if (l.state !== state) told.push(l.artifact_id)
  }
  return told
}
