import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, placeFrom } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { saysTheSame } from '@office/draw'
import { link, type LinkRow } from '../store/link.ts'
import type { HeldFile } from './held.ts'
import type { Work } from './keeper.ts'
import { sourceFor, statesOf, type Into } from './link-states.ts'
import { asOfToday, type Author } from './save.ts'
import type { PlacedLink } from './served-type.ts'
import { trailOf } from './trails.ts'

export type LinkState = 'current' | 'changed' | 'gone' | 'not_visible_to_you' | 'not_checked_yet'
export interface LinkedNumber {
  readonly link: PlacedLink
  readonly state: LinkState
  readonly from: string
  readonly id?: string
  readonly now?: string
}
export interface MovedNumber {
  readonly place: string
  readonly state: string
  readonly lastKnown?: string
  readonly now?: string
  readonly from: string
}
export interface NotCurrentLinks {
  readonly moved: readonly MovedNumber[]
  readonly notCheckable: number
}

const mostDependents = 20,
  mostNamed = 20
const whyKept = {
  changed:
    'other labels stand beside the cell now, so it may be another number. Look at each with a trace, and link the right cell, or ask a person and name the link in updateLinks with "oldIsFine": true',
  gone: 'the number is gone from its file, or the file is in the bin. Link another one, or type a number in its place',
  not_visible_to_you: 'you may not open the file behind it',
} as const
const fromOne = Effect.fn('fromOne')(function* (
  work: Work,
  into: Into,
  source: string,
  links: readonly PlacedLink[],
  author: Author,
): Effect.fn.Return<readonly LinkedNumber[], Trouble> {
  const its = yield* work.tx.one(artifact.one, { id: source })
  if (its === undefined)
    return links.map((l) => ({
      link: l,
      state: into.older === undefined ? 'gone' : 'not_checked_yet',
      from: 'A file that was deleted for good',
    }))
  if (its.role === null)
    return links.map((l) => ({ link: l, state: 'not_visible_to_you', from: 'Another file that you cannot open' }))
  if (into.older === undefined && !its.gone) yield* asOfToday(work, source, 'main', author)
  const about = yield* sourceFor(work, source, into),
    named = (l: PlacedLink, address: string = l.address) => ({
      link: l,
      id: source,
      from: `${address} in "${its.title}"`,
    })
  if (about === 'gone' || about === 'unknown')
    return links.map((l) => ({ ...named(l), state: about === 'gone' ? 'gone' : 'not_checked_yet' }))
  const known = new Map(
    (about.draft !== undefined || into.older !== undefined ? [] : yield* work.tx.all(link.into, { artifact: into.id }))
      .filter((r) => r.state === 'current' && r.checked_to >= about.row.revision)
      .map((r) => [`${r.link_id} ${r.mark}`, r.address]),
  )
  const says = yield* statesOf(
    work,
    about,
    links.filter((l) => !known.has(`${l.id} ${l.mark}`)),
    `${into.id} ${into.draft ?? into.older ?? ''}`,
  )
  return links.map((l): LinkedNumber => {
    const { address, ...its } = says.get(l.id) ?? { state: 'current', address: known.get(`${l.id} ${l.mark}`) }
    return { ...named(l, address), ...its }
  })
})
export const linkedNumbers = Effect.fn('linkedNumbers')(function* (
  work: Work,
  into: Into,
  links: readonly PlacedLink[],
  author: Author,
): Effect.fn.Return<readonly LinkedNumber[], Trouble> {
  const by = Map.groupBy(links, (l) => l.artifact),
    found = new Map<string, LinkedNumber>()
  for (const [source, its] of by)
    for (const one of yield* fromOne(work, into, source, its, author)) found.set(one.link.id, one)
  return links.flatMap((l) => found.get(l.id) ?? [])
})
export const notCurrentLinks = Effect.fn('notCurrentLinks')(function* (
  work: Work,
  into: Into,
  links: readonly PlacedLink[],
  author: Author,
): Effect.fn.Return<NotCurrentLinks, Trouble> {
  const all = yield* linkedNumbers(work, into, links, author)
  return {
    moved: all
      .filter((n) => n.state !== 'current' && n.state !== 'not_visible_to_you')
      .map(({ link: { shownAt, shown }, state, from, now }) => ({
        place: shownAt,
        state,
        ...(shown === '' ? {} : { lastKnown: shown }),
        ...(now === undefined ? {} : { now }),
        from,
      })),
    notCheckable: all.filter((n) => n.state === 'not_visible_to_you').length,
  }
})
export const keptAsTheyAre = Effect.fn('keptAsTheyAre')(function* (
  work: Work,
  into: Into,
  links: readonly PlacedLink[],
  author: Author,
): Effect.fn.Return<readonly string[], Trouble> {
  const kept = (yield* linkedNumbers(work, into, links, author)).filter(
    (n) => n.state !== 'current' && n.state !== 'not_checked_yet',
  )
  return Object.entries(whyKept).flatMap(([state, why]) => {
    const places = [...new Set(kept.filter((n) => n.state === state).map((n) => n.link.shownAt))]
    return places.length === 0
      ? []
      : [
          `Not updated, because ${why}: ${places.slice(0, mostNamed).join(', ')}${places.length > mostNamed ? ` and ${places.length - mostNamed} more` : ''}`,
        ]
  })
})
export interface Dependent {
  readonly id: string
  readonly title: string
  readonly type: string
  readonly revision: number
  readonly numbers: number
}
const dependentsOn = Effect.fn('dependentsOn')(function* (
  work: Work,
  held: HeldFile,
): Effect.fn.Return<readonly Dependent[], Trouble> {
  const rows = yield* work.tx.all(link.from, { source: held.key.artifact }),
    about = held.key.branch === 'main' ? yield* work.about(held.key.artifact) : undefined,
    markOf = held.file.marks(),
    marks = new Map<string, string | undefined>(),
    found: Dependent[] = []
  if (about === undefined || isRefusal(about) || rows.length === 0) return []
  const trail = yield* trailOf(work, about, Math.min(...rows.map((r) => r.source_revision)))
  const isMoved = (r: LinkRow): boolean => {
    const place = trail.follow(placeFrom(r.source_place), r.source_revision),
      now = place === undefined ? undefined : (marks.get(place) ?? markOf(place))
    if (place !== undefined) marks.set(place, now)
    return now === undefined || !saysTheSame(r.mark, now)
  }
  for (const [id, its] of Map.groupBy(rows.filter(isMoved), (r) => r.artifact_id)) {
    const row = yield* work.tx.one(artifact.one, { id })
    if (row !== undefined && row.role !== null && !row.gone)
      found.push({ id, title: row.title, type: row.type, revision: row.revision, numbers: its.length })
  }
  return found
})
const todo =
  'Bring each up to date with edit: its id, its revision as "baseRevision", and "edits":[{"edit":"updateLinks","links":"all"}]'
interface AllDependents {
  readonly files: readonly Dependent[]
  readonly more?: number
  readonly todo: string
}
export const everyDependent = Effect.fn('everyDependent')(function* (
  work: Work,
  changed: readonly HeldFile[],
): Effect.fn.Return<readonly Dependent[], Trouble> {
  const found = new Map<string, Dependent>()
  for (const held of changed)
    for (const its of yield* dependentsOn(work, held))
      found.set(its.id, { ...its, numbers: its.numbers + (found.get(its.id)?.numbers ?? 0) })
  return [...found.values()].toSorted((a, b) =>
    b.numbers === a.numbers ? a.id.localeCompare(b.id) : b.numbers - a.numbers,
  )
})
export function dependentsSaid(
  all: readonly Dependent[],
  from = 0,
  most = mostDependents,
): { readonly dependents?: AllDependents } {
  const files = all.slice(from, from + most),
    more = all.length - from - files.length
  return files.length === 0 ? {} : { dependents: { files, ...(more === 0 ? {} : { more }), todo } }
}
