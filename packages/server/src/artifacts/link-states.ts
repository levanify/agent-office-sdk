import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, placeFrom, type Place } from '@office/core'
import { saysTheSame } from '@office/draw'
import { artifact } from '../store/artifact.ts'
import { link } from '../store/link.ts'
import type { About, Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import { trailOf } from './trails.ts'
import type { Paper } from './workbench.ts'

export interface Linked {
  readonly id: string
  readonly artifact: string
  readonly sourcePlace: Place
  readonly revision: number
  readonly mark: string
}
export interface Into {
  readonly id: string
  readonly draft?: string | undefined
  readonly older?: number | undefined
}
export interface SourceSays {
  readonly state: 'current' | 'changed' | 'gone' | 'not_checked_yet'
  readonly address?: string
  readonly now?: string
}

export const sourceFor = Effect.fn('sourceFor')(function* (
  work: Work,
  source: string,
  { id, draft, older }: Into,
): Effect.fn.Return<About | 'gone' | 'unknown', Trouble> {
  const inside = draft === undefined ? undefined : yield* work.about(source, draft),
    about = inside === undefined || isRefusal(inside) ? yield* work.about(source) : inside
  if (older === undefined) return isRefusal(about) || about.row.gone ? 'gone' : about
  const then = yield* work.tx.one(link.whenMade, { source, artifact: id, revision: older })
  return isRefusal(about) || then === undefined
    ? 'unknown'
    : then.gone
      ? 'gone'
      : { ...about, row: { ...about.row, revision: then.revision, gone: false } }
})
export const statesOf = Effect.fn('statesOf')(function* (
  work: Work,
  about: About,
  links: readonly Linked[],
  which: string,
): Effect.fn.Return<ReadonlyMap<string, SourceSays>, Trouble> {
  if (links.length === 0) return new Map()
  const revision = about.draft?.revision ?? about.row.revision,
    trail = yield* trailOf(work, about, Math.min(...links.map((l) => l.revision))),
    places = new Map(links.map((l) => [l.id, trail.follow(l.sourcePlace, l.revision)]))
  const read = yield* work.apart('marks', `${about.row.id}@${revision} for ${which}`, () =>
    Effect.gen(function* () {
      return {
        takes: {
          of: yield* paperOf(work, about),
          places: [...new Set(places.values())].filter((p) => p !== undefined),
        },
        revision,
      }
    }),
  )
  return new Map(
    links.map((l): readonly [string, SourceSays] => {
      const place = places.get(l.id),
        now = place === undefined || isRefusal(read) ? undefined : read.made[place]
      if (place !== undefined && isRefusal(read)) return [l.id, { state: 'not_checked_yet' }]
      if (now === undefined || now.isEmpty)
        return [l.id, { state: 'gone', ...(now === undefined ? {} : { address: now.at }) }]
      return [
        l.id,
        saysTheSame(l.mark, now.mark)
          ? { state: 'current', address: now.at }
          : { state: 'changed', address: now.at, now: now.shown },
      ]
    }),
  )
})

const linksOf = Effect.fn('linksOf')(function* (
  work: Work,
  about: About,
  into: Into,
): Effect.fn.Return<readonly (Linked & { readonly wasGone?: boolean; readonly checkedTo?: number })[], Trouble> {
  if (into.draft === undefined && into.older === undefined)
    return (yield* work.tx.all(link.into, { artifact: into.id })).map((r) => ({
      id: r.link_id,
      artifact: r.source_id,
      sourcePlace: placeFrom(r.source_place),
      revision: r.source_revision,
      mark: r.mark,
      wasGone: r.state === 'gone',
      checkedTo: r.checked_to,
    }))
  const read = yield* work.apart('links', `${into.id} ${into.draft ?? into.older ?? ''}`, () =>
    Effect.gen(function* () {
      return {
        takes: { of: yield* paperOf(work, about, into.older) },
        revision: into.older ?? about.draft?.revision ?? about.row.revision,
      }
    }),
  )
  return isRefusal(read) ? [] : read.made
})
export const lostIn = Effect.fn('lostIn')(function* (
  work: Work,
  about: About,
  revision?: number,
): Effect.fn.Return<readonly string[], Trouble> {
  const draft = about.draft?.draft_id,
    into: Into = {
      id: about.row.id,
      draft,
      older: draft === undefined && revision !== undefined && revision < about.row.revision ? revision : undefined,
    },
    lost: string[] = []
  for (const [source, links] of Map.groupBy(yield* linksOf(work, about, into), (l) => l.artifact)) {
    const its = yield* work.tx.one(artifact.one, { id: source }),
      shut = its !== undefined && its.role === null && work.asking.who !== undefined
    if (into.older === undefined && (its === undefined || its.gone)) {
      lost.push(...links.map((l) => l.id))
      continue
    }
    if (its === undefined || shut || links.every((l) => l.checkedTo !== undefined && l.checkedTo >= its.revision)) {
      lost.push(...links.filter((l) => l.wasGone === true).map((l) => l.id))
      continue
    }
    const from = yield* sourceFor(work, source, into)
    if (from === 'unknown') continue
    const states =
      from === 'gone'
        ? undefined
        : yield* statesOf(work, from, links, `what is lost in ${into.id} ${draft ?? into.older ?? ''}`)
    lost.push(...links.filter((l) => states === undefined || states.get(l.id)?.state === 'gone').map((l) => l.id))
  }
  return lost.sort()
})
export const shownPaper = Effect.fn('shownPaper')(function* (
  work: Work,
  about: About,
  revision?: number,
): Effect.fn.Return<Paper, Trouble> {
  return { ...(yield* paperOf(work, about, revision)), lost: yield* lostIn(work, about, revision) }
})
