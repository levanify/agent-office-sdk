import { Stopped } from '../artifacts/signals.ts'
import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type EditPrincipal, type Recorded, type Refusal, type StoredEdit } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { Item } from '../artifacts/merged-parts.ts'
import { withRest } from '../artifacts/merged-parts.ts'
import { reviewingAs } from '../artifacts/edit-principal.ts'
import { askedIn, tryMerge } from '../artifacts/merging.ts'
import { linksInside, otherNumbers, withNewest } from '../artifacts/numbers-inside.ts'
import { contextFor, zonedNow } from '../artifacts/save.ts'
import { trailOf, type Trail } from '../artifacts/trails.ts'
import { draft, type Confirmed, type DraftRow } from '../store/draft.ts'
import { draftFile, type DraftFile } from '../store/draft-file.ts'
import { reviewItem, type Decided, type ReviewItem } from '../store/review-item.ts'
import { draftLinks, together } from './draft-links.ts'
import { printOfContent } from '../store/together/transaction.ts'
import type { Call } from './handler.ts'

export interface Part {
  readonly principal: EditPrincipal
  readonly main: Opened
  readonly branch: Opened
}
interface InFile extends Item {
  readonly file: string
}
export interface Compared {
  readonly open: number
  readonly going: ReadonlyMap<string, readonly StoredEdit[]>
  readonly decided: ReadonlyMap<string, readonly Decided[]>
  readonly shown: ReadonlyMap<string, ReadonlyMap<string, string>>
  readonly toReview: () => Effect.Effect<Refusal | undefined, Trouble>
}

export interface ReviewedVersion {
  readonly id: string
  readonly revision: number
  readonly fileRevision: number
}
export const reviewOf = (draft: string, versions: readonly ReviewedVersion[]): string =>
  `rv_${printOfContent([draft, versions.toSorted((a, b) => (a.id < b.id ? -1 : a.id === b.id ? 0 : 1))])}`
export const agreedPlace = 'agreed'
export const agreedAt = (revision: number): string => `version ${revision}`
export interface Parts {
  readonly parts: readonly Part[]
  readonly isWhole: boolean
}
const agreement = (kept: readonly ReviewItem[], { artifact_id: file, revision }: DraftFile): string | undefined =>
  kept.find((k) => k.artifact_id === file && k.place === agreedPlace && k.based_on === agreedAt(revision))
    ?.decided_by ?? undefined
export const partsOf = Effect.fn('partsOf')(function* (
  work: Work,
  its: DraftRow,
): Effect.fn.Return<Parts | Refusal, Trouble> {
  const all = yield* work.tx.all(draftFile.of, { draft: its.id }),
    kept = yield* work.tx.all(reviewItem.of, { draft: its.id }),
    theirs = new Map<string, string | undefined>()
  for (const file of all) {
    const about = yield* work.about(file.artifact_id)
    if (isRefusal(about) || needs(about.role, 'editor') !== undefined)
      theirs.set(file.artifact_id, agreement(kept, file))
  }
  const isAgreed = [...theirs.values()].every((by) => by !== undefined),
    whole = yield* loaded(
      work,
      its,
      all.filter((f) => isAgreed || !theirs.has(f.artifact_id)).map((f) => f.artifact_id),
      theirs,
    )
  if (isRefusal(whole) || whole !== undefined) return isRefusal(whole) ? whole : { parts: whole, isWhole: isAgreed }
  const mine = yield* loaded(
    work,
    its,
    all.filter((f) => !theirs.has(f.artifact_id)).map((f) => f.artifact_id),
    new Map(),
  )
  return mine === undefined || isRefusal(mine) ? (mine ?? notThere()) : { parts: mine, isWhole: false }
})
const loaded = Effect.fn('loaded')(function* (
  work: Work,
  its: DraftRow,
  files: readonly string[],
  theirs: ReadonlyMap<string, string | undefined>,
): Effect.fn.Return<readonly Part[] | Refusal | undefined, Trouble> {
  const parts: Part[] = []
  yield* work.needed(
    files.flatMap((artifact) =>
      ['main', its.id].map((branch) => ({ artifact, branch, how: 'save' as const, agreedBy: theirs.get(artifact) })),
    ),
  )
  for (const id of files) {
    const main = yield* work.opened(id),
      branch = yield* work.opened(id, its.id)
    if (main === undefined || branch === undefined || needs(main.role, 'editor') !== undefined) return undefined
    if (main.row.gone)
      return refuse(
        'deleted',
        main.agreed === undefined ? `"${main.row.title}" is in the bin` : `${anotherFile}, and it is in the bin`,
      )
    yield* work.reach(main.held, branch.draft?.began_at ?? 0)
    yield* work.reach(branch.held, 0)
    const principal = yield* reviewingAs(work, main)
    if (isRefusal(principal)) return principal
    parts.push({ main, branch, principal })
  }
  const needsFirst = new Map(
      parts.map((p) => [p.main.row.id, new Set(p.branch.held.file.links().map((l) => String(l.artifact)))]),
    ),
    out: Part[] = []
  while (out.length < parts.length) {
    const next = parts.find(
      (p) =>
        !out.includes(p) &&
        parts.every((q) => q === p || out.includes(q) || needsFirst.get(p.main.row.id)?.has(q.main.row.id) !== true),
    )
    if (next === undefined)
      return refuse(
        'unsupported',
        `These files show each other's numbers in a circle: ${parts
          .filter((p) => !out.includes(p))
          .map((p) => (p.main.agreed === undefined ? p.main.row.title : 'another file that you cannot open'))
          .join(', ')}`,
      )
    out.push(next)
  }
  return out
})
export const anotherFile = 'This draft also changes another file that you cannot open'
const choicesOf = (kept: readonly ReviewItem[], file: string): ReadonlyMap<string, ReviewItem> =>
  new Map(kept.filter((k) => k.artifact_id === file).map((k) => [k.place, k]))
const decisionIn = (its: ReviewItem | undefined): readonly Decided[] =>
  its === undefined || its.choice === null || its.decided_by === null
    ? []
    : [
        {
          place: its.shown_at,
          choice: its.choice,
          choices: its.shown.choices,
          person: its.decided_by,
          ...(its.by_agent === null ? {} : { agent: its.by_agent }),
        },
      ]
const review = Effect.fn('review')(function* (
  work: Work,
  its: DraftRow,
  files: readonly string[],
  items: readonly InFile[],
): Effect.fn.Return<void, Trouble> {
  yield* work.tx.tell(reviewItem.remove, { draft: its.id, files, keep: items.map((i) => i.id) })
  for (const i of items)
    yield* work.tx.tell(reviewItem.put, {
      id: i.id,
      draft: its.id,
      artifact: i.file,
      place: i.place,
      shownAt: i.shownAt,
      why: i.why,
      shown: JSON.stringify(i.rest.length === 0 ? i.sides : { ...i.sides, rest: i.rest }),
      based: i.based,
    })
  yield* work.tx.tell(draft.put, { id: its.id, state: 'review' })
})
interface Between {
  readonly found: readonly { readonly file: string; readonly item: Item }[]
  readonly shown: ReadonlyMap<string, ReadonlyMap<string, string>>
}
const numbersBetween = Effect.fn('numbersBetween')(function* (
  work: Work,
  parts: readonly Part[],
  going: ReadonlyMap<string, readonly StoredEdit[]>,
  kept: readonly ReviewItem[],
): Effect.fn.Return<Between, Trouble> {
  const refused: Refusal[] = [],
    files = new Set(parts.map((p) => p.main.row.id)),
    found: { readonly file: string; readonly item: Item }[] = [],
    shown = new Map<string, ReadonlyMap<string, string>>(),
    tried: { readonly main: Opened; readonly made: Recorded }[] = [],
    trails = new Map<string, Trail>()
  if (files.size < 2) return { found, shown }
  for (const { main } of parts) trails.set(main.row.id, yield* trailOf(work, main, 0))
  const goingThrough = Effect.gen(function* () {
    for (const { main, branch, principal } of parts) {
      const file = main.row.id,
        sides = { main: main.held, branch: branch.held },
        inside = linksInside(sides, files),
        now = yield* zonedNow(work, main.row.workspace_id),
        settle = { now, fresh: 'no' } as const,
        context = contextFor(work, main.role, now, new Map(), {
          refused: (why) => {
            refused.push(why)
          },
          file: () => undefined,
          upload: () => undefined,
          trail: (source) => trails.get(source.row.id),
        })
      const newest = withNewest(main.held, going.get(file) ?? [], inside, context, settle, principal),
        asked = askedIn(main, branch.draft?.began_at ?? 0, choicesOf(kept, file))
      for (const other of withRest('numbers', otherNumbers(sides, inside, newest))) asked.put(other)
      found.push(...asked.items().map((item) => ({ file, item })))
      shown.set(file, newest.shown)
      const made =
        newest.edits.length === 0 ? undefined : main.held.file.accept(newest.edits, settle, { principal }, 'undo')
      if (made === undefined || 'refusal' in made) continue
      tried.push({ main, made })
      const ways = main.type.wentIn(made)
      if (ways !== undefined)
        trails.set(
          file,
          yield* trailOf(work, main, 0, [{ id: file, revision: main.held.revision + 1, undoes: [], ways }]),
        )
    }
  })
  yield* Effect.ensuring(
    goingThrough,
    Effect.sync(() => {
      for (const { main, made } of tried.toReversed()) main.held.file.takeBack(made)
    }),
  )
  const [refusal] = refused
  if (refusal !== undefined) return yield* new Stopped({ refusal })
  return { found, shown }
})
export const compared = Effect.fn('compared')(function* (
  work: Work,
  call: Call,
  its: DraftRow,
  parts: readonly Part[],
): Effect.fn.Return<Compared | Refusal, Trouble> {
  const kept = yield* work.tx.all(reviewItem.of, { draft: its.id }),
    items: InFile[] = [],
    going = new Map<string, readonly StoredEdit[]>(),
    decided = new Map<string, readonly Decided[]>()
  for (const { main, branch, principal } of parts) {
    const found = yield* tryMerge(work, main, branch, principal, choicesOf(kept, main.row.id), (relied) =>
      call.desk.looks.changed(work, relied),
    )
    if (isRefusal(found)) return found
    going.set(main.row.id, found.edits)
    decided.set(
      main.row.id,
      found.items.flatMap((i) => decisionIn(kept.find((k) => k.id === i.id))),
    )
    items.push(...found.items.map((i) => ({ ...i, file: main.row.id })))
  }
  const { found, shown } = yield* numbersBetween(work, parts, going, kept)
  for (const { file, item } of found) {
    items.push({ ...item, file })
    decided.set(file, [...(decided.get(file) ?? []), ...decisionIn(kept.find((k) => k.id === item.id))])
  }
  return {
    open: items.filter((i) => i.choice === undefined).length,
    going,
    decided,
    shown,
    toReview: () =>
      Effect.gen(function* () {
        const allowed: Confirmed[] = its.state === 'review' ? [...its.allowed] : []
        for (const { main, branch } of parts) {
          const links = yield* draftLinks(work, call, main, branch, its.state === 'review' ? its.allowed : [])
          if (isRefusal(links)) return links
          allowed.push(...links)
        }
        yield* work.tx.tell(draft.allow, { id: its.id, allowed: JSON.stringify(together(allowed)) })
        yield* review(
          work,
          its,
          parts.map((p) => p.main.row.id),
          items,
        )
        return undefined
      }),
  }
})
