import { isRefusal, type Refusal } from '@office/core'
import { link } from '../store/link.ts'
import { job } from '../store/job.ts'
import { freshId } from '../store/together/transaction.ts'
import type { PlacedLink } from './served-type.ts'
import type { Opened, Work } from './keeper.ts'
import { paperOf } from './paper.ts'

export async function keepLinks(work: Work, opened: Opened): Promise<void> {
  await writeLinks(work, opened.row.id, opened.held.file.links())
}
export async function writeLinks(work: Work, id: string, now: readonly PlacedLink[]): Promise<void> {
  const places = new Set<string>(now.map((l) => l.place)), before = await work.tx.all(link.into, { artifact: id }), there = new Map(before.map((l) => [l.place, l]))
  for (const l of now) if (isNew(l, there.get(l.place))) await work.tx.tell(link.put, { artifact: id, place: l.place, source: l.artifact, address: l.address, sourcePlace: l.sourcePlace, revision: l.revision, mark: l.mark })
  const gone = before.map((l) => l.place).filter((p) => !places.has(p))
  if (gone.length > 0) await work.tx.tell(link.remove, { artifact: id, places: gone })
  if ((await work.tx.all(link.from, { source: id })).length > 0) await work.tx.tell(job.care, { id: freshId('j'), what: 'refresh links', about: id, seconds: 0 })
}
const isNew = (now: PlacedLink, before: { readonly source_id: string; readonly source_place: string; readonly mark: string; readonly source_revision: number } | undefined): boolean =>
  before === undefined || before.source_id !== now.artifact || before.source_place !== now.sourcePlace || before.mark !== now.mark || before.source_revision !== now.revision

export async function checkLinks(work: Work, id: string): Promise<Refusal | undefined> {
  const all = await work.tx.all(link.from, { source: id }), source = await work.about(id), isThere = !isRefusal(source) && !source.row.gone
  if (all.length === 0) return undefined
  const read = isThere ? await work.apart('marks', id, async () => { const of = await paperOf(work, source); return { takes: { of, places: [...new Set(all.map((l) => l.source_place))] }, revision: of.revision } }) : undefined
  if (isRefusal(read)) return read
  for (const l of all) {
    const mark = read?.made[l.source_place], state = mark === undefined ? 'gone' : mark === l.mark ? 'current' : 'changed', revision = read?.revision ?? l.checked_to
    if (l.state !== state || l.checked_to !== revision) await work.tx.tell(link.checked, { artifact: l.artifact_id, place: l.place, source: id, state, revision, mark: l.mark })
  }
  return undefined
}
