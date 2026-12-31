import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { change } from '../store/change.ts'
import { agentFor, person } from '../store/person.ts'
import type { ByAgent } from '../store/review-item.ts'
import type { Lately } from '../store/together/folders.ts'
import type { Answer } from './handler.ts'

export interface Paged {
  readonly after?: string | undefined
  readonly limit: number
  readonly since?: number | undefined
}
const beyond = 9_000_000_000_000
export const beforeOf = (after: string | undefined): number =>
  after !== undefined && /^\d{1,15}$/.test(after) ? Number(after) : beyond
export function latelyShown({ changed_at: at, changed_by: by, changed_app: app, review }: Lately): object {
  return {
    ...(at === null ? {} : { at: at.toISOString() }),
    ...(by === null ? {} : { by: app === null ? by : agentFor(app, by) }),
    ...(review === null ? {} : { review }),
  }
}
interface By {
  readonly person: string
  readonly agent?: ByAgent | undefined
}
export function decisionBy(
  { person, agent }: By,
  names: ReadonlyMap<string, string>,
): { readonly by: string; readonly via: 'web' | 'agent'; readonly why?: string; readonly handedOverBy?: string } {
  const name = names.get(person) ?? 'Someone'
  return agent === undefined
    ? { by: name, via: 'web' }
    : {
        by: agentFor(agent.app, name),
        via: 'agent',
        why: agent.why,
        handedOverBy: names.get(agent.handedBy) ?? 'Someone',
      }
}
export const history = Effect.fn('history')(function* (
  work: Work,
  about: About,
  input: Paged,
): Effect.fn.Return<Answer['body'], Trouble> {
  const rows = yield* work.tx.all(change.list, {
      artifact: about.row.id,
      branch: about.draft?.draft_id ?? 'main',
      before: beforeOf(input.after),
      since: input.since ?? -1,
      limit: input.limit + 1,
    }),
    shown = rows.slice(0, input.limit)
  const names = new Map(
      (yield* work.tx.all(person.some, {
        ids: [
          ...new Set(
            shown.flatMap((r) => [
              r.person_id,
              ...(r.decided ?? []).flatMap((d) => [d.person, ...(d.agent === undefined ? [] : [d.agent.handedBy])]),
            ]),
          ),
        ],
      })).map((p) => [p.id, p.name]),
    ),
    last = shown.at(-1)
  return {
    changes: shown.map((r) => ({
      id: r.id,
      revision: r.revision,
      by: r.via === 'system' ? 'Agent Office' : (names.get(r.person_id) ?? 'Someone'),
      at: r.at.toISOString(),
      says: r.says,
      via: r.via,
      request: r.request_id,
      ...(r.edited ? {} : { edited: false }),
      ...(r.decided === null || r.decided.length === 0
        ? {}
        : {
            decisions: r.decided.map(({ place, choice, choices, ...who }) => ({
              place,
              choice,
              choices,
              ...decisionBy(who, names),
            })),
          }),
    })),
    ...(rows.length > input.limit && last !== undefined ? { next: String(last.revision) } : {}),
  }
})
