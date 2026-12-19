import { isRefusal, placeFrom } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { saysTheSame } from '@office/draw'
import { link, type LinkRow } from '../store/link.ts'
import type { HeldFile } from './held.ts'
import type { Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import { asOfToday, type Author } from './save.ts'
import type { PlacedLink } from './served-type.ts'
import { trailOf } from './trails.ts'

export type LinkState = 'current' | 'changed' | 'gone' | 'not_visible_to_you' | 'not_checked_yet'
export interface LinkedNumber { readonly link: PlacedLink; readonly state: LinkState; readonly from: string; readonly id?: string; readonly now?: string }
export interface MovedNumber { readonly place: string; readonly state: string; readonly lastKnown?: string; readonly now?: string; readonly from: string }
export interface NotCurrentLinks { readonly moved: readonly MovedNumber[]; readonly notCheckable: number }

const mostDependents = 20, mostNamed = 20
const whyKept = {
  changed: 'other labels stand beside the cell now, so it may be another number. Look at each with a trace, and link the right cell, or ask a person and name the link in updateLinks with "oldIsFine": true',
  gone: 'the number is gone from its file, or the file is in the bin. Link another one, or type a number in its place',
  not_visible_to_you: 'you may not open the file behind it',
} as const
async function fromOne(work: Work, id: string, source: string, links: readonly PlacedLink[], author: Author, draft: string | undefined): Promise<readonly LinkedNumber[]> {
  const its = await work.tx.one(artifact.one, { id: source })
  if (its === undefined || its.role === null) return links.map((l) => ({ link: l, state: 'not_visible_to_you', from: 'Another file that you cannot open' }))
  const inside = draft === undefined ? undefined : await work.about(source, draft), isInside = inside !== undefined && !isRefusal(inside), about = its.gone ? undefined : isInside ? inside : await asOfToday(work, source, 'main', author), named = (l: PlacedLink, address: string = l.address) => ({ link: l, id: source, from: `${address} in "${its.title}"` })
  if (about === undefined || isRefusal(about)) return links.map((l) => ({ ...named(l), state: 'gone' }))
  const checked = new Map((isInside ? [] : await work.tx.all(link.into, { artifact: id })).filter((r) => r.state === 'current' && r.checked_to >= about.row.revision).map((r) => [`${r.link_id} ${r.mark}`, r.address])), open = links.filter((l) => !checked.has(`${l.id} ${l.mark}`))
  const trail = open.length === 0 ? undefined : await trailOf(work, about, Math.min(...open.map((l) => l.revision))), placeNow = new Map(open.map((l) => [l.id, trail?.follow(l.sourcePlace, l.revision)]))
  const places = [...new Set(placeNow.values())].filter((p) => p !== undefined), read = open.length === 0 ? undefined : await work.apart('marks', `${source} for ${id} ${draft ?? ''}`, async () => ({ takes: { of: await paperOf(work, about), places }, revision: about.draft?.revision ?? about.row.revision }))
  return links.map((l): LinkedNumber => {
    const known = checked.get(`${l.id} ${l.mark}`), place = placeNow.get(l.id)
    if (known !== undefined) return { ...named(l, known), state: 'current' }
    if (place === undefined) return { ...named(l), state: 'gone' }
    if (read === undefined || isRefusal(read)) return { ...named(l), state: 'not_checked_yet' }
    const now = read.made[place]
    if (now === undefined || now.isEmpty) return { ...named(l, now?.at), state: 'gone' }
    return saysTheSame(l.mark, now.mark) ? { ...named(l, now.at), state: 'current' } : { ...named(l, now.at), state: 'changed', now: now.shown }
  })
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
export async function keptAsTheyAre(work: Work, id: string, links: readonly PlacedLink[], author: Author, draft: string | undefined): Promise<readonly string[]> {
  const kept = (await linkedNumbers(work, id, links, author, draft)).filter((n) => n.state !== 'current' && n.state !== 'not_checked_yet')
  return Object.entries(whyKept).flatMap(([state, why]) => {
    const places = [...new Set(kept.filter((n) => n.state === state).map((n) => n.link.shownAt))]
    return places.length === 0 ? [] : [`Not updated, because ${why}: ${places.slice(0, mostNamed).join(', ')}${places.length > mostNamed ? ` and ${places.length - mostNamed} more` : ''}`]
  })
}
export interface Dependent { readonly id: string; readonly title: string; readonly type: string; readonly revision: number; readonly numbers: number }
async function dependentsOn(work: Work, held: HeldFile): Promise<readonly Dependent[]> {
  const rows = await work.tx.all(link.from, { source: held.key.artifact }), about = held.key.branch === 'main' ? await work.about(held.key.artifact) : undefined, markOf = held.file.marks(), marks = new Map<string, string | undefined>(), found: Dependent[] = []
  if (about === undefined || isRefusal(about) || rows.length === 0) return []
  const trail = await trailOf(work, about, Math.min(...rows.map((r) => r.source_revision)))
  const isMoved = (r: LinkRow): boolean => { const place = trail.follow(placeFrom(r.source_place), r.source_revision), now = place === undefined ? undefined : marks.get(place) ?? markOf(place); if (place !== undefined) marks.set(place, now); return now === undefined || !saysTheSame(r.mark, now) }
  for (const [id, its] of Map.groupBy(rows.filter(isMoved), (r) => r.artifact_id)) {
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
