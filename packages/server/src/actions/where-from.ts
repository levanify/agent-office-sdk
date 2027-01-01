import { Effect } from 'effect'
import { isRefusal, type Refusal } from '@office/core'
import type { TraceStep } from '@office/draw'
import { needs } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import type { Into } from '../artifacts/link-states.ts'
import { linkedNumbers, notCurrentLinks, type LinkedNumber } from '../artifacts/linked-numbers.ts'
import type { PlacedLink } from '../artifacts/served-type.ts'
import { sourceFor } from '../artifacts/source-files.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import { typedBy, type Typed } from '../artifacts/who-typed.ts'
import { authorOf } from './edit.ts'
import type { Answer, Call } from './handler.ts'

const mostStale = 40
export const now = ({ row, draft: its }: About): number => its?.revision ?? row.revision
export const intoOf = (about: About, revision = now(about)): Into => ({
  id: about.row.id,
  draft: about.draft?.draft_id,
  older: revision < now(about) ? revision : undefined,
})
const sourceOf = Effect.fn('sourceOf')(function* (
  work: Work,
  from: string,
): Effect.fn.Return<{ readonly id?: string; readonly from?: string } | Refusal, Trouble> {
  const id = /\bup_\w+/.exec(from)?.[0]
  if (id === undefined) return {}
  const its = yield* sourceFor(work, id)
  if (isRefusal(its)) return its
  return its === undefined
    ? { from: from.replace(id, 'a file that you cannot open') }
    : { id, from: from.replace(id, `"${its.name}"`) }
})
export const sources = Effect.fn('sources')(function* (
  work: Work,
  call: Call,
  about: About,
  revision: number,
  all: readonly PlacedLink[],
  steps: readonly TraceStep[],
): Effect.fn.Return<readonly unknown[] | Refusal, Trouble> {
  const into = intoOf(about, revision),
    places = steps.flatMap(({ at }) => at ?? []),
    typed =
      places.length === 0 || about.role === undefined || needs(about.role, 'editor') !== undefined
        ? new Map<string, Typed>()
        : yield* typedBy(work, about, revision, places)
  if (isRefusal(typed)) return typed
  const numbers = new Map((yield* linkedNumbers(work, into, all, authorOf(call))).map((n) => [n.link.id, n])),
    out: unknown[] = []
  for (const { link, kind, at, ...step } of steps) {
    const its = link === undefined ? undefined : numbers.get(link)
    const source = its === undefined ? yield* sourceOf(work, step.from) : {}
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
})
const tracedLink = ({ link, ...its }: LinkedNumber, depth: number | undefined): unknown => ({
  place: link.shownAt,
  link: link.id,
  ...(link.shown === '' ? {} : its.state === 'gone' ? { lastKnown: link.shown } : { value: link.shown }),
  ...(depth === undefined ? {} : { depth }),
  ...its,
})
export const staleIn = Effect.fn('staleIn')(function* (
  work: Work,
  call: Call,
  into: Into,
  links: readonly PlacedLink[],
): Effect.fn.Return<Answer['body'], Trouble> {
  const { moved, notCheckable } = yield* notCurrentLinks(work, into, links, authorOf(call)),
    shown = moved.slice(0, mostStale)
  return {
    ...(moved.length === 0 ? {} : { notCurrent: shown }),
    ...(notCheckable === 0 ? {} : { notCheckable }),
    ...(moved.length > mostStale
      ? { notes: [`${moved.length - mostStale} more linked numbers are not current. trace shows them all`] }
      : {}),
  }
})
