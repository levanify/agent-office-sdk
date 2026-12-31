import type { Trouble } from '../artifacts/trouble.ts'
import { Effect, Result } from 'effect'
import {
  readAs,
  isRefusal,
  PersonId,
  refuse,
  type CellFind,
  type FilterView,
  type DuplicateKeys,
  type SplitFields,
  type Refusal,
  type Role,
} from '@office/core'
import type { SourceKind } from '@office/draw'
import { needs } from '../access/roles.ts'
import type { About, Apart, Work } from '../artifacts/keeper.ts'
import { fileOf } from '../artifacts/marks.ts'
import { lostIn, shownPaper } from '../artifacts/link-states.ts'
import { paperOf } from '../artifacts/paper.ts'
import type { FileDifference, PlacedLink, ReadKind, ReadPart } from '../artifacts/served-type.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import { zonedNow } from '../artifacts/save.ts'
import type { Marks } from '../store/look.ts'
import { comparedFiles } from './compared-documents.ts'
import type { Answer, Call } from './handler.ts'
import { whyNotShown } from './too-large.ts'
import type { Paged } from './past.ts'
import { marksOf } from './showing.ts'
import { intoOf, now, sources, staleIn } from './where-from.ts'

const heavy = 500_000
export interface Found {
  readonly revision: number
  readonly body: Answer['body']
  readonly marks?: Marks
  readonly isOnlyALook?: true
}
export interface Input extends Paged {
  readonly id: string
  readonly what:
    | 'outline'
    | 'content'
    | 'object'
    | 'picture'
    | 'view'
    | 'comments'
    | 'history'
    | 'comparison'
    | 'trace'
    | 'checks'
    | 'macros'
    | 'addIns'
    | 'dependents'
    | 'edits'
    | 'capabilities'
    | 'presentation'
    | 'items'
    | 'draft'
    | 'approval'
  readonly place?: string | undefined
  readonly places?: readonly string[] | undefined
  readonly filterView?: FilterView | undefined
  readonly duplicates?: DuplicateKeys | undefined
  readonly split?: SplitFields | undefined
  readonly find?: CellFind | undefined
  readonly only?: SourceKind | undefined
  readonly draft?: string | undefined
  readonly revision?: number | undefined
  readonly since?: number | undefined
  readonly comparedWith?: string | undefined
  readonly categories?: readonly FileDifference['category'][] | undefined
}

const oldEnough = (about: About, revision: number): Refusal | undefined =>
  needs(about.role, 'editor') ??
  (revision > now(about) || revision < 0
    ? refuse('invalid', `The file is at version ${now(about)}`)
    : about.draft !== undefined && revision !== now(about)
      ? refuse('unsupported', 'Only the latest version of a draft can be read')
      : undefined)
export const comparison = Effect.fn('comparison')(function* (
  work: Work,
  about: About,
  input: Input,
): Effect.fn.Return<Found | Refusal, Trouble> {
  if (input.comparedWith !== undefined) return yield* comparedFiles(work, about, input, input.comparedWith)
  const { draft: its } = about,
    from = its === undefined ? input.since : its.began_at,
    to = input.revision ?? now(about)
  if (from === undefined) return needs(about.role, 'editor') ?? refuse('invalid', 'Name the older version in "since"')
  const no = oldEnough(about, to) ?? (its === undefined ? oldEnough(about, from) : undefined)
  if (no !== undefined) return no
  const compared = yield* work.apart('compare', '', () =>
    Effect.gen(function* () {
      return {
        takes: {
          before: yield* paperOf(work, { ...about, draft: undefined }, from),
          after: yield* paperOf(work, about, to),
        },
        revision: to,
      }
    }),
  )
  if (isRefusal(compared)) return compared
  const { made: all, revision } = compared,
    skip = Number(input.after ?? 0)
  return {
    revision,
    body: {
      differenceCount: all.length,
      differences: all.slice(skip, skip + input.limit),
      ...(all.length > skip + input.limit ? { next: String(skip + input.limit) } : {}),
    },
  }
})
export const picture = Effect.fn('picture')(function* (
  work: Work,
  call: Call,
  about: About,
  role: Role,
  input: Input,
): Effect.fn.Return<Found | Refusal, Trouble> {
  const index = Number(input.after ?? 0),
    wanted = input.revision ?? now(about),
    no = wanted === now(about) ? undefined : oldEnough(about, wanted)
  if (no !== undefined) return no
  if (input.places !== undefined && input.place !== undefined)
    return refuse('invalid', 'Name one place in "place", or several in "places"')
  const all: (Apart<'picture'> & { readonly place: string | undefined })[] = []
  for (const place of input.places ?? [input.place]) {
    const drawn = yield* work.apart('picture', JSON.stringify([role, place ?? null]), () =>
      Effect.gen(function* () {
        return {
          takes: {
            of: yield* shownPaper(work, about, wanted),
            place,
            index,
            role,
            now: yield* zonedNow(work, about.row.workspace_id),
          },
          revision: wanted,
        }
      }),
    )
    if (isRefusal(drawn))
      return input.places === undefined ? drawn : refuse(drawn.refused, `${place ?? ''}: ${drawn.message}`)
    all.push({ ...drawn, place })
  }
  const file = fileOf(about.row.id, about.draft?.draft_id ?? 'main'),
    links = new Map(all.flatMap(({ made }) => made.links.map((l) => [l.id, l]))),
    oldest = Math.min(wanted, ...all.map(({ revision }) => revision))
  return {
    revision: oldest,
    body: {
      title: about.row.title,
      ...picturesSaid(all, index, input.places !== undefined),
      ...(yield* staleIn(work, call, intoOf(about, oldest), [...links.values()])),
    },
    marks: wanted === now(about) ? all.map(({ revision, made }) => ({ file, revision, marks: made.marks })) : [],
  }
})
function picturesSaid(
  all: readonly (Apart<'picture'> & { readonly place: string | undefined })[],
  index: number,
  several: boolean,
): Answer['body'] {
  const said = all.map(({ made, place }) => ({
      place: place ?? '',
      picture: Buffer.from(made.bytes).toString('base64'),
      ...(made.notExact.length === 0 ? {} : { notExact: made.notExact }),
      more: made.pages - index - 1,
    })),
    [only] = said
  if (several)
    return { pictures: said.map(({ more, ...one }) => ({ ...one, ...(more < 1 ? {} : { next: String(index + 1) }) })) }
  return only === undefined
    ? {}
    : {
        picture: only.picture,
        ...(only.notExact === undefined ? {} : { notExact: only.notExact }),
        ...(only.more < 1 ? {} : { next: String(index + 1) }),
      }
}
export const view = Effect.fn('view')(function* (
  work: Work,
  call: Call,
  about: About,
  role: Role,
  { place, since, revision }: Input,
): Effect.fn.Return<Found | Refusal, Trouble> {
  const wanted = now(about),
    mayEdit = !call.who.only_reads && needs(role, 'editor') === undefined
  if (revision !== undefined && revision !== wanted)
    return refuse('unsupported', 'A view always shows the latest version. Ask for a picture of an older one')
  if (!about.type.capabilities.view)
    return refuse('unsupported', 'This server cannot show this file in a chat. Read its content instead')
  if (since === wanted) {
    const links = yield* work.apart('links', JSON.stringify([role, place ?? null]), () =>
      Effect.gen(function* () {
        return {
          takes: { of: yield* paperOf(work, about), shown: { role, place } },
          revision: wanted,
        }
      }),
    )
    if (isRefusal(links)) return links
    if (place !== undefined || links.made.length === 0)
      return {
        revision: wanted,
        body: { mayEdit, ...(yield* staleIn(work, call, intoOf(about), links.made)) },
        isOnlyALook: true,
      }
  }
  const seen = yield* work.apart('view', JSON.stringify([role, place ?? null]), () =>
    Effect.gen(function* () {
      return {
        takes: { of: yield* shownPaper(work, about, wanted), place, role },
        revision: wanted,
      }
    }),
  )
  if (isRefusal(seen)) return seen
  const { made, revision: at } = seen
  return {
    revision: at,
    body: { mayEdit, view: made.view, ...(yield* staleIn(work, call, intoOf(about), made.links)) },
    marks: [{ file: fileOf(about.row.id, about.draft?.draft_id ?? 'main'), revision: at, marks: made.marks }],
  }
})
interface Reading {
  readonly part: ReadPart
  readonly links: readonly PlacedLink[]
  readonly revision: number
  readonly marks: Marks
}
const reading = Effect.fn('reading')(function* (
  work: Work,
  about: About,
  input: Input,
  what: ReadKind,
): Effect.fn.Return<Reading | Refusal, Trouble> {
  const { role, row, draft: its } = about,
    branch = its?.draft_id ?? 'main',
    revision = input.revision ?? now(about),
    isNow = revision === now(about),
    actor = readAs(PersonId, work.asking.who?.person_id),
    ask = {
      editingAs:
        Result.isSuccess(actor) && work.asking.who?.only_reads === false && needs(role, 'editor') === undefined
          ? actor.success
          : undefined,
      revision,
      what,
      place: input.place,
      after: input.after,
      limit: input.limit,
      role: role ?? 'viewer',
      only: input.only,
      find: input.find,
      split: input.split,
      duplicates: input.duplicates,
      filterView: input.filterView,
    }
  if (isNow && (yield* isLight(work, about, what)) && (yield* lostIn(work, about)).length === 0) {
    const opened = yield* work.file(input.id, branch)
    if (!isRefusal(opened)) {
      const { file } = opened.held,
        part = file.read(ask)
      return isRefusal(part)
        ? part
        : {
            part,
            links: what === 'comments' ? [] : file.linksShown(ask.role, input.place),
            revision: opened.held.revision,
            marks: marksOf(opened.held, part.marks.keys()),
          }
    }
  }
  const no = isNow ? undefined : oldEnough(about, revision)
  if (no !== undefined) return no
  const found = yield* work.apart('read', role ?? '', () =>
    Effect.gen(function* () {
      return {
        takes: { of: yield* shownPaper(work, about, revision), ask },
        revision,
      }
    }),
  )
  return isRefusal(found)
    ? whyNotShown(role, found)
    : {
        ...found.made,
        revision: found.revision,
        marks: isNow
          ? [
              {
                file: fileOf(row.id, branch),
                revision: found.revision,
                marks: Object.fromEntries(found.made.part.marks),
              },
            ]
          : [],
      }
})
const isLight = Effect.fn('isLight')(function* (
  work: Work,
  { row, draft: its }: About,
  what: ReadKind,
): Effect.fn.Return<boolean, Trouble> {
  return (
    (what !== 'checks' && work.isOpen(row.id, its?.draft_id ?? 'main')) ||
    ((yield* work.tx.one(snapshot.before, { artifact: row.id, revision: row.revision }))?.size ?? 0) < heavy
  )
})
export const readingOf = Effect.fn('readingOf')(function* (
  work: Work,
  call: Call,
  about: About,
  input: Input,
  what: ReadKind,
): Effect.fn.Return<Found | Refusal, Trouble> {
  const found = yield* reading(work, about, input, what)
  if (isRefusal(found)) return found
  const {
      part: { marks: _, sources: steps, comments, ...part },
      links,
      revision,
      marks,
    } = found,
    traced = what === 'trace' ? yield* sources(work, call, about, revision, links, steps ?? []) : undefined
  if (isRefusal(traced)) return traced
  return {
    revision,
    marks,
    body: {
      ...part,
      ...(comments === undefined ? {} : { comments: yield* named(work, comments) }),
      ...(traced !== undefined
        ? { sources: traced }
        : what === 'comments'
          ? {}
          : yield* staleIn(work, call, intoOf(about, revision), links)),
    },
  }
})
const named = Effect.fn('named')(function* (
  work: Work,
  comments: NonNullable<ReadPart['comments']>,
): Effect.fn.Return<ReadPart['comments'], Trouble> {
  const names = new Map(
    (yield* work.tx.all(person.some, { ids: [...new Set(comments.map((c) => c.by))] })).map((p) => [p.id, p.name]),
  )
  return comments.map((c) => ({ ...c, by: names.get(c.by) ?? c.by }))
})
