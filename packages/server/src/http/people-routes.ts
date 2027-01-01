import { type Page, type Ask, everyMethod, get, idIn, nothingHere, post } from './route.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import { byDefault, isRefusal, taking, type Refusal } from '@office/core'
import { Effect, Schema } from 'effect'
import { answered, bodyAs, refused } from './answers.ts'
import { keyOf } from './caller.ts'
import type { Doors } from './doors.ts'
import { movesText } from './moving-pages.ts'

const word = Schema.String.check(Schema.isMaxLength(300))
const NewWorkspace = taking({ name: word, zone: byDefault(word, 'UTC'), changeId: Schema.optional(word) }),
  Named = taking({ name: word }),
  NewOwner = taking({ person: word })

const used = (now: number, most: number | null): { readonly used: number; readonly most?: number } => ({
  used: now,
  ...(most === null ? {} : { most }),
})
type Known = Exclude<Effect.Success<ReturnType<Doors['settings']['me']>>, Refusal>
function shownMe(
  {
    desk: {
      keeper: {
        world: { right },
      },
    },
    origin,
    people,
  }: Doors,
  { administrators, planEndsAt, move, ...me }: Known,
): unknown {
  const {
      organisation: { name },
      administrator,
    } = me,
    its = { organisation: name, administrator, plan_ends_at: planEndsAt }
  const all = [
    right.notice(its, administrators),
    move === undefined ? undefined : movesText(name, administrator, move),
  ].filter((one) => one !== undefined)
  return {
    ...me,
    mayBeShared: me.mayBeShared && people.kind !== 'me',
    peopleFrom: people.kind,
    everyone: `organization:${me.organisation.id}`,
    mcp: `${origin}/mcp`,
    onlyReads: right.refusal(right.arrival(), its) !== undefined,
    ...(all.length === 0 ? {} : { notice: all.join('. ') }),
  }
}
export function peopleRoutes(doors: Doors): readonly Page[] {
  const { settings, origin } = doors
  const as = <T>(
    ask: Ask,
    run: (key: string) => Effect.Effect<T | Refusal, Trouble>,
    show: (value: T) => unknown = (value) => value,
  ): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      const key = keyOf(ask, doors),
        value = isRefusal(key) ? key : yield* run(key)
      return isRefusal(value) ? refused(value) : answered(show(value))
    })
  const taking = <A, T>(
    ask: Ask,
    schema: Schema.Codec<A, unknown>,
    run: (key: string, asked: A) => Effect.Effect<T | Refusal, Trouble>,
    show?: (value: T) => unknown,
  ): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      return yield* as(
        ask,
        (key) =>
          Effect.gen(function* () {
            const asked = yield* bodyAs(ask, schema)
            return isRefusal(asked) ? asked : yield* run(key, asked)
          }),
        show,
      )
    })

  return [
    get('/v1/me', (ask) => as(ask, settings.me.bind(settings), (me) => shownMe(doors, me))),
    get('/v1/organisation', (ask) =>
      as(ask, settings.planAndUse.bind(settings), (its) => ({
        ...(its.plan === null ? {} : { plan: its.plan }),
        ...(its.ends_at === null ? {} : { endsAt: its.ends_at.toISOString() }),
        files: used(its.files, its.most_files),
        agentWork: used(its.agent_work, its.most_agent_work),
      })),
    ),
    post('/v1/organisation/delete', (ask) =>
      taking(
        ask,
        Named,
        (key, { name }) => settings.deleteOrganisation(key, name, doors.now()),
        ({ until }) => ({ status: 'done', until: until.toISOString(), bringBack: `${origin}/organisation/back` }),
      ),
    ),
    get('/v1/people', (ask) => as(ask, settings.people.bind(settings), (people) => ({ people }))),
    get('/v1/access/:id', (ask) => as(ask, (key) => settings.access(key, idIn(ask)))),
    get('/v1/approvals/:id', (ask) =>
      as(
        ask,
        (key) => settings.approval(key, idIn(ask)),
        ({ state, shows, asked_by: askedBy, app_name: name, kind, ends_at: ends }) => ({
          state,
          ...shows,
          askedBy,
          ...(kind === 'web' ? {} : { app: name }),
          endsAt: ends.toISOString(),
        }),
      ),
    ),
    post('/v1/workspaces', (ask) =>
      taking(ask, NewWorkspace, (key, { name, zone, changeId }) => settings.addWorkspace(key, name, zone, changeId)),
    ),
    get('/v1/ownerless', (ask) => as(ask, settings.ownerless.bind(settings), (files) => ({ files }))),
    post('/v1/ownerless/:id', (ask) =>
      taking(ask, NewOwner, (key, { person }) => settings.giveOwner(key, idIn(ask), person)),
    ),
    { method: everyMethod, path: '/v1/*', answer: () => Effect.sync(nothingHere) },
  ]
}
