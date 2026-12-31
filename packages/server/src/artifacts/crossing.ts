import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { artifact, type Artifact } from '../store/artifact.ts'
import { sharing } from '../store/together/sharing.ts'
import type { Opened, Work } from './keeper.ts'
import type { GuardedPart, PlacedLink } from './served-type.ts'

export interface Exactly {
  readonly mark?: string
  readonly people: readonly string[]
}
export interface Crossing {
  readonly name: string
  readonly detail: string
  readonly files: readonly string[]
  readonly exactly: Exactly
}
const listed = (names: readonly string[]): string =>
  names.length > 8 ? `${names.slice(0, 8).join(', ')} and ${names.length - 8} more` : names.join(', ')

export type WasConfirmed = (source: string, person: string, link: PlacedLink | undefined) => boolean
export const whoCannot = Effect.fn('whoCannot')(function* (
  work: Work,
  opened: Opened,
  source: string,
  names: readonly string[],
): Effect.fn.Return<string, Trouble> {
  const groups = (yield* work.tx.all(sharing.groupsThatCannotRead, { artifact: opened.row.id, source })).map(
    (g) => g.name,
  )
  const [first = '', ...others] = groups,
    all = [`${first.charAt(0).toUpperCase()}${first.slice(1)}`, ...others].join(' and ')
  return groups.length === 0
    ? `${listed(names)} cannot open that file`
    : `${all} can open this, also whoever joins later, and not that file. Today that is ${listed(names)}`
})
export const unconfirmed = Effect.fn('unconfirmed')(function* (
  work: Work,
  opened: Opened,
  before: ReadonlyMap<string, string | undefined> | undefined,
  people?: ReadonlySet<string>,
  wasConfirmed: WasConfirmed = () => false,
): Effect.fn.Return<readonly Crossing[] | Refusal, Trouble> {
  const shown = new Map(opened.held.file.links().map((l) => [l.id, l])),
    found = (yield* work.tx.all(sharing.unreadableSources, { artifact: opened.row.id })).filter(
      (l) =>
        (before === undefined || before.has(l.link_id)) &&
        (people === undefined || people.has(l.person_id)) &&
        !wasConfirmed(l.source_id, l.person_id, shown.get(l.link_id)),
    )
  const by = new Map<
    string,
    { readonly source: string; readonly names: readonly string[]; readonly people: readonly string[] }
  >()
  for (const l of found) {
    by.set(l.link_id, {
      source: l.source_id,
      names: [...(by.get(l.link_id)?.names ?? []), l.name],
      people: [...(by.get(l.link_id)?.people ?? []), l.person_id],
    })
  }
  const out: Crossing[] = []
  for (const [id, { source, names, people: their }] of by) {
    const its = yield* work.tx.one(artifact.one, { id: source })
    if (its === undefined || its.role === null)
      return refuse(
        'not_allowed',
        'This shows a number from a file that you cannot open. Somebody who can open it has to do this',
      )
    if (its.restricted && its.role < 4)
      return refuse(
        'not_allowed',
        `"${its.title}" is restricted to some people. Only its owner can show numbers from it to others`,
      )
    const link = shown.get(id),
      was = before?.get(id)
    out.push({
      name:
        link === undefined
          ? 'A number'
          : `${link.shownAt}: ${was === undefined || was === link.shown ? '' : `${was} becomes `}${link.shown}`,
      detail: `From ${link?.address ?? 'a place'} in "${its.title}". ${yield* whoCannot(work, opened, source, names)}. They will see this number`,
      files: [source],
      exactly: { ...(link === undefined ? {} : { mark: link.mark }), people: their.toSorted() },
    })
  }
  return out.sort((a, b) => {
    const left = JSON.stringify(a),
      right = JSON.stringify(b)
    return left < right ? -1 : left === right ? 0 : 1
  })
})
const partKey = (part: GuardedPart): string => JSON.stringify([part.from, part.what, part.place, part.role])
export const existingParts = (opened: Opened): ReadonlySet<string> => new Set(opened.held.file.guarded().map(partKey))
export const addedParts = (opened: Opened, before: ReadonlySet<string>): readonly GuardedPart[] =>
  opened.held.file
    .guarded()
    .filter((part) => part.from !== undefined && part.from !== opened.row.id && !before.has(partKey(part)))

export const protectedParts = Effect.fn('protectedParts')(function* (
  work: Work,
  opened: Opened,
  parts: readonly GuardedPart[],
  among?: ReadonlySet<string>,
): Effect.fn.Return<Crossing[] | Refusal, Trouble> {
  const out: Crossing[] = []
  for (const part of parts) {
    if (part.from === undefined || part.from === opened.row.id) continue
    const all = yield* work.tx.all(sharing.cannotRead, {
        artifact: opened.row.id,
        source: part.from,
        role: part.role === 'editor' ? 3 : 2,
      }),
      people = among === undefined ? all : all.filter((p) => among.has(p.id))
    if (people.length === 0) continue
    const its = yield* work.tx.one(artifact.one, { id: part.from })
    if (its?.role !== 4)
      return refuse(
        'not_allowed',
        `The ${part.what} at ${part.place} was first written in another file. Only an owner of that file can show it to ${listed(people.map((p) => p.name))}. Take it out first`,
      )
    out.push({
      name: `The ${part.what} at ${part.place}`,
      detail: `First written in "${its.title}". ${listed(people.map((p) => p.name))} will see it`,
      files: [part.from],
      exactly: { people: people.map((p) => p.id).toSorted() },
    })
  }
  return out
})
export const partsFromElsewhere = Effect.fn('partsFromElsewhere')(function* (
  work: Work,
  opened: Opened,
  among: ReadonlySet<string>,
): Effect.fn.Return<readonly Crossing[] | Refusal, Trouble> {
  const out = yield* protectedParts(work, opened, opened.held.file.guarded(), among)
  if (isRefusal(out)) return out
  let source = opened.row.first_from
  while (source !== null) {
    const original: Artifact | undefined = yield* work.tx.one(artifact.one, { id: source })
    if (original === undefined || original.gone)
      return refuse(
        'not_allowed',
        'The source of this copy is unavailable. Its sharing permissions cannot be confirmed',
      )
    const readers = yield* work.tx.all(sharing.cannotRead, { artifact: opened.row.id, source, role: 1 })
    const people = readers.filter((p) => among.has(p.id))
    if (people.length > 0) {
      if (original.role === null || (original.restricted && original.role < 4))
        return refuse('not_allowed', 'An owner of the source file must approve sharing this copy with new readers')
      out.push({
        name: `Content copied from "${original.title}"`,
        detail: `${listed(people.map((p) => p.name))} will see this copy but cannot open the source`,
        files: [source],
        exactly: { people: people.map((p) => p.id).toSorted() },
      })
    }
    source = original.first_from
  }
  return out
})
