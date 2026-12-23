import {
  isRefusal,
  PersonId,
  refuse,
  type CellFind,
  type FilterView,
  type RecordOrder,
  type BoardAt,
  type RecordGrid,
  type RecordFilter,
  type RecordGroup,
  type DuplicateKeys,
  type SplitFields,
  type Refusal,
  type Role,
} from '@office/core'
import type { SourceKind, TraceStep } from '@office/draw'
import { needs } from '../access/roles.ts'
import type { About, Apart, Work } from '../artifacts/keeper.ts'
import { fileOf } from '../artifacts/marks.ts'
import { lostIn, shownPaper, type Into } from '../artifacts/link-states.ts'
import { paperOf } from '../artifacts/paper.ts'
import { linkedNumbers, notCurrentLinks, type LinkedNumber } from '../artifacts/linked-numbers.ts'
import { typedBy, type Typed } from '../artifacts/who-typed.ts'
import type { FileDifference, PlacedLink, ReadKind, ReadPart } from '../artifacts/served-type.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import { sourceFor } from '../artifacts/source-files.ts'
import { zonedNow } from '../artifacts/save.ts'
import type { Marks } from '../store/look.ts'
import { boardProjection, visibleCells } from '../artifacts/board-binding.ts'
import { comparedFiles } from './compared-documents.ts'
import { authorOf } from './edit.ts'
import type { Answer, Call } from './handler.ts'
import type { Paged } from './past.ts'
import { marksOf } from './showing.ts'

const heavy = 500_000,
  mostStale = 40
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
    | 'dependents'
    | 'edits'
    | 'capabilities'
    | 'presentation'
    | 'items'
    | 'draft'
    | 'approval'
  readonly place?: string | undefined
  readonly places?: readonly string[] | undefined
  readonly recordGroup?: RecordGroup | undefined
  readonly recordFilter?: RecordFilter | undefined
  readonly boardAt?: BoardAt | undefined
  readonly recordGrid?: RecordGrid | undefined
  readonly recordOrder?: RecordOrder | undefined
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
export const now = ({ row, draft: its }: About): number => its?.revision ?? row.revision
const intoOf = (about: About, revision = now(about)): Into => ({
  id: about.row.id,
  draft: about.draft?.draft_id,
  older: revision < now(about) ? revision : undefined,
})
export async function comparison(work: Work, about: About, input: Input): Promise<Found | Refusal> {
  if (input.comparedWith !== undefined) return comparedFiles(work, about, input, input.comparedWith)
  const { draft: its } = about,
    from = its === undefined ? input.since : its.began_at,
    to = input.revision ?? now(about)
  if (from === undefined) return needs(about.role, 'editor') ?? refuse('invalid', 'Name the older version in "since"')
  const no = oldEnough(about, to) ?? (its === undefined ? oldEnough(about, from) : undefined)
  if (no !== undefined) return no
  const compared = await work.apart('compare', '', async () => ({
    takes: { before: await paperOf(work, { ...about, draft: undefined }, from), after: await paperOf(work, about, to) },
    revision: to,
  }))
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
}
export async function picture(
  work: Work,
  call: Call,
  about: About,
  role: Role,
  input: Input,
): Promise<Found | Refusal> {
  const index = Number(input.after ?? 0),
    wanted = input.revision ?? now(about),
    no = wanted === now(about) ? undefined : oldEnough(about, wanted)
  if (no !== undefined) return no
  if (input.places !== undefined && input.place !== undefined)
    return refuse('invalid', 'Name one place in "place", or several in "places"')
  const all: (Apart<'picture'> & { readonly place: string | undefined })[] = []
  for (const place of input.places ?? [input.place]) {
    const drawn = await work.apart('picture', JSON.stringify([role, place ?? null]), async () => ({
      takes: {
        of: await shownPaper(work, about, wanted),
        place,
        index,
        role,
        now: await zonedNow(work, about.row.workspace_id),
      },
      revision: wanted,
    }))
    if (isRefusal(drawn))
      return input.places === undefined ? drawn : refuse(drawn.refused, `${place ?? ''}: ${drawn.message}`)
    all.push({ ...drawn, place })
  }
  const file = fileOf(about.row.id, about.draft?.draft_id ?? 'main'),
    links = new Map(all.flatMap(({ made }) => made.links.map((l) => [l.id, l])))
  return {
    revision: wanted,
    body: {
      title: about.row.title,
      ...picturesSaid(all, index, input.places !== undefined),
      ...(await staleIn(work, call, intoOf(about, wanted), [...links.values()])),
    },
    marks: wanted === now(about) ? all.map(({ revision, made }) => ({ file, revision, marks: made.marks })) : [],
  }
}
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
export async function view(
  work: Work,
  call: Call,
  about: About,
  role: Role,
  { place, since, revision }: Input,
): Promise<Found | Refusal> {
  const wanted = now(about),
    mayEdit = !call.who.only_reads && needs(role, 'editor') === undefined
  if (revision !== undefined && revision !== wanted)
    return refuse('unsupported', 'A view always shows the latest version. Ask for a picture of an older one')
  if (!about.type.capabilities.view)
    return refuse('unsupported', 'This server cannot show this file in a chat. Read its content instead')
  if (since === wanted) {
    const links = await work.apart('links', JSON.stringify([role, place ?? null]), async () => ({
      takes: { of: await paperOf(work, about), shown: { role, place } },
      revision: wanted,
    }))
    if (isRefusal(links)) return links
    if (place !== undefined || links.made.length === 0)
      return {
        revision: wanted,
        body: { mayEdit, ...(await staleIn(work, call, intoOf(about), links.made)) },
        isOnlyALook: true,
      }
  }
  const seen = await work.apart('view', JSON.stringify([role, place ?? null]), async () => ({
    takes: { of: await shownPaper(work, about, wanted), place, role },
    revision: wanted,
  }))
  if (isRefusal(seen)) return seen
  const { made, revision: at } = seen
  return {
    revision: at,
    body: { mayEdit, view: made.view, ...(await staleIn(work, call, intoOf(about), made.links)) },
    marks: [{ file: fileOf(about.row.id, about.draft?.draft_id ?? 'main'), revision: at, marks: made.marks }],
  }
}
async function sourceOf(work: Work, from: string): Promise<{ readonly id?: string; readonly from?: string } | Refusal> {
  const id = /\bup_\w+/.exec(from)?.[0]
  if (id === undefined) return {}
  const its = await sourceFor(work, id)
  if (isRefusal(its)) return its
  return its === undefined
    ? { from: from.replace(id, 'a file that you cannot open') }
    : { id, from: from.replace(id, `"${its.name}"`) }
}
async function sources(
  work: Work,
  call: Call,
  about: About,
  revision: number,
  all: readonly PlacedLink[],
  steps: readonly TraceStep[],
): Promise<readonly unknown[] | Refusal> {
  const into = intoOf(about, revision),
    places = steps.flatMap(({ at }) => at ?? []),
    typed =
      places.length === 0 || about.role === undefined || needs(about.role, 'editor') !== undefined
        ? new Map<string, Typed>()
        : await typedBy(work, about, revision, places)
  if (isRefusal(typed)) return typed
  const numbers = new Map((await linkedNumbers(work, into, all, authorOf(call))).map((n) => [n.link.id, n])),
    out: unknown[] = []
  for (const { link, kind, at, ...step } of steps) {
    const its = link === undefined ? undefined : numbers.get(link)
    const source = its === undefined ? await sourceOf(work, step.from) : {}
    if (isRefusal(source)) return source
    out.push(
      its === undefined
        ? {
            ...step,
            ...source,
            ...(at === undefined ? undefined : typed.get(at)),
            ...(kind === undefined ? {} : { state: kind }),
          }
        : tracedLink(its, step.depth),
    )
  }
  return out
}
const tracedLink = ({ link, ...its }: LinkedNumber, depth: number | undefined): unknown => ({
  place: link.shownAt,
  link: link.id,
  ...(link.shown === '' ? {} : its.state === 'gone' ? { lastKnown: link.shown } : { value: link.shown }),
  ...(depth === undefined ? {} : { depth }),
  ...its,
})
async function staleIn(work: Work, call: Call, into: Into, links: readonly PlacedLink[]): Promise<Answer['body']> {
  const { moved, notCheckable } = await notCurrentLinks(work, into, links, authorOf(call)),
    shown = moved.slice(0, mostStale)
  return {
    ...(moved.length === 0 ? {} : { notCurrent: shown }),
    ...(notCheckable === 0 ? {} : { notCheckable }),
    ...(moved.length > mostStale
      ? { notes: [`${moved.length - mostStale} more linked numbers are not current. trace shows them all`] }
      : {}),
  }
}
interface Reading {
  readonly part: ReadPart
  readonly links: readonly PlacedLink[]
  readonly revision: number
  readonly marks: Marks
}
async function reading(work: Work, about: About, input: Input, what: ReadKind): Promise<Reading | Refusal> {
  const { role, row, draft: its } = about,
    branch = its?.draft_id ?? 'main',
    revision = input.revision ?? now(about),
    isNow = revision === now(about),
    actor = PersonId.safeParse(work.asking.who?.person_id),
    ask = {
      editingAs:
        actor.success && work.asking.who?.only_reads === false && needs(role, 'editor') === undefined
          ? actor.data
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
      recordOrder: input.recordOrder,
      recordGrid: input.recordGrid,
      recordFilter: input.recordFilter,
      recordGroup: input.recordGroup,
    }
  if (isNow && (await isLight(work, about)) && (await lostIn(work, about)).length === 0) {
    const opened = work.file(input.id, branch)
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
  const found = await work.apart('read', role ?? '', async () => ({
    takes: { of: await shownPaper(work, about, revision), ask },
    revision,
  }))
  return isRefusal(found)
    ? found.refused === 'too_large' && needs(role, 'editor') !== undefined
      ? refuse(
          'too_large',
          'This file is too large to be shown on this server to somebody who may not edit it. Somebody with the role editor can read more of it, and download it as it was uploaded',
        )
      : found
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
}
async function isLight(work: Work, { row, draft: its }: About): Promise<boolean> {
  return (
    work.isOpen(row.id, its?.draft_id ?? 'main') ||
    ((await work.tx.one(snapshot.before, { artifact: row.id, revision: row.revision }))?.size ?? 0) < heavy
  )
}
export async function readingOf(
  work: Work,
  call: Call,
  about: About,
  input: Input,
  what: ReadKind,
): Promise<Found | Refusal> {
  const view = input.boardAt === undefined ? undefined : boardProjection(work, input.boardAt, input)
  if (view !== undefined && isRefusal(view)) return view
  const found = await reading(work, about, view === undefined ? input : { ...input, ...view }, what)
  if (isRefusal(found)) return found
  const {
      part: { marks: _, sources: steps, comments, ...part },
      links,
      revision,
      marks,
    } = found,
    traced = what === 'trace' ? await sources(work, call, about, revision, links, steps ?? []) : undefined
  if (isRefusal(traced)) return traced
  return {
    revision,
    marks,
    body: {
      ...(view === undefined || input.recordGrid === undefined ? part : visibleCells(part, input.recordGrid.columns)),
      ...(comments === undefined ? {} : { comments: await named(work, comments) }),
      ...(traced !== undefined
        ? { sources: traced }
        : what === 'comments'
          ? {}
          : await staleIn(work, call, intoOf(about, revision), links)),
    },
  }
}
async function named(work: Work, comments: NonNullable<ReadPart['comments']>): Promise<ReadPart['comments']> {
  const names = new Map(
    (await work.tx.all(person.some, { ids: [...new Set(comments.map((c) => c.by))] })).map((p) => [p.id, p.name]),
  )
  return comments.map((c) => ({ ...c, by: names.get(c.by) ?? c.by }))
}
