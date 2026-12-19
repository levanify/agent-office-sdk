import { isRefusal, placeFrom } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { link } from '../store/link.ts'
import type { HeldFile } from './held.ts'
import type { Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import { asOfToday, type Author } from './save.ts'
import type { PlacedLink } from './served-type.ts'

export type LinkState = 'current' | 'changed' | 'gone' | 'not_visible_to_you' | 'not_checked_yet'
export interface LinkedNumber { readonly link: PlacedLink; readonly state: LinkState; readonly from: string; readonly id?: string; readonly now?: string }
export interface MovedNumber { readonly place: string; readonly state: string; readonly lastKnown?: string; readonly now?: string; readonly from: string }
export interface NotCurrentLinks { readonly moved: readonly MovedNumber[]; readonly notCheckable: number }

const mostDependents = 20
async function fromOne(work: Work, id: string, source: string, links: readonly PlacedLink[], author: Author, draft: string | undefined): Promise<readonly LinkedNumber[]> {
  const its = await work.tx.one(artifact.one, { id: source })
  if (its === undefined || its.role === null) return links.map((l) => ({ link: l, state: 'not_visible_to_you', from: 'Another file that you cannot open' }))
  const inside = draft === undefined ? undefined : await work.about(source, draft), isInside = inside !== undefined && !isRefusal(inside), about = its.gone ? undefined : isInside ? inside : await asOfToday(work, source, 'main', author), named = (l: PlacedLink) => ({ link: l, id: source, from: `${l.address} in "${its.title}"` })
  if (about === undefined || isRefusal(about)) return links.map((l) => ({ ...named(l), state: 'gone' }))
  const checked = new Set((isInside ? [] : await work.tx.all(link.into, { artifact: id })).filter((r) => r.state === 'current' && r.checked_to >= about.row.revision).map((r) => `${r.link_id} ${r.mark}`)), open = links.filter((l) => !checked.has(`${l.id} ${l.mark}`))
  const places = [...new Set(open.map((l) => l.sourcePlace))], read = open.length === 0 ? undefined : await work.apart('marks', `${source} for ${id} ${draft ?? ''}`, async () => ({ takes: { of: await paperOf(work, about), places }, revision: about.draft?.revision ?? about.row.revision }))
  return links.map((l): LinkedNumber => {
    if (checked.has(`${l.id} ${l.mark}`)) return { ...named(l), state: 'current' }
    if (read === undefined || isRefusal(read)) return { ...named(l), state: 'not_checked_yet' }
    const now = read.made[l.sourcePlace]
    return now === undefined ? { ...named(l), state: 'gone' } : now.mark === l.mark ? { ...named(l), state: 'current' } : { ...named(l), state: 'changed', now: now.shown }
  })
}
export async function keptAsTheyAre(work: Work, links: readonly PlacedLink[]): Promise<readonly string[]> {
  const shut = new Set<string>()
  for (const source of new Set(links.map((l) => l.artifact))) { const its = await work.tx.one(artifact.one, { id: source }); if (its === undefined || its.role === null || its.gone) shut.add(source) }
  const places = [...new Set(links.filter((l) => shut.has(l.artifact)).map((l) => l.shownAt))]
  return places.length === 0 ? [] : [`Not updated, because the file behind it is in the bin or you may not open it: ${places.slice(0, mostDependents).join(', ')}${places.length > mostDependents ? ` and ${places.length - mostDependents} more` : ''}`]
}
export async function linkedNumbers(work: Work, id: string, links: readonly PlacedLink[], author: Author, draft?: string): Promise<readonly LinkedNumber[]> {
  const by = Map.groupBy(links, (l) => l.artifact), found = new Map<string, LinkedNumber>()
  for (const [source, its] of by) for (const one of await fromOne(work, id, source, its, author, draft)) found.set(one.link.id, one)
  return links.flatMap((l) => found.get(l.id) ?? [])
}
export async function notCurrentLinks(work: Work, id: string, links: readonly PlacedLink[], author: Author, draft?: string): Promise<NotCurrentLinks> {
  const all = await linkedNumbers(work, id, links, author, draft)
  return {
    moved: all.filter((n) => n.state !== 'current' && n.state !== 'not_visible_to_you').map(({ link: { shownAt, shown }, state, from, now }) => ({ place: shownAt, state, ...(shown === '' ? {} : { lastKnown: shown }), ...(now === undefined ? {} : { now }), from })),
    notCheckable: all.filter((n) => n.state === 'not_visible_to_you').length,
  }
}
export interface Dependent { readonly id: string; readonly title: string; readonly type: string; readonly revision: number; readonly numbers: number }
async function dependentsOn(work: Work, held: HeldFile): Promise<readonly Dependent[]> {
  const rows = await work.tx.all(link.from, { source: held.key.artifact }), markOf = held.file.marks(), marks = new Map([...new Set(rows.map((r) => r.source_place))].map((p) => [p, markOf(placeFrom(p))])), found: Dependent[] = []
  for (const [id, its] of Map.groupBy(rows.filter((r) => marks.get(r.source_place) !== r.mark), (r) => r.artifact_id)) {
    const row = await work.tx.one(artifact.one, { id })
    if (row !== undefined && row.role !== null && !row.gone) found.push({ id, title: row.title, type: row.type, revision: row.revision, numbers: its.length })
  }
  return found
}
const todo = 'Bring each up to date with edit: its id, its revision as "baseRevision", and "edits":[{"edit":"updateLinks","links":"all"}]'
export async function dependents(work: Work, changed: readonly HeldFile[]): Promise<{ readonly dependents?: { readonly files: readonly Dependent[]; readonly todo: string } }> {
  const found = new Map<string, Dependent>()
  for (const held of changed) for (const its of await dependentsOn(work, held)) found.set(its.id, { ...its, numbers: its.numbers + (found.get(its.id)?.numbers ?? 0) })
  const files = [...found.values()].sort((a, b) => b.numbers - a.numbers).slice(0, mostDependents)
  return files.length === 0 ? {} : { dependents: { files, todo } }
}
