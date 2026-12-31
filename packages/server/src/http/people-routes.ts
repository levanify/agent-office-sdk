import type { Trouble } from '../artifacts/trouble.ts'
import { byDefault, isRefusal, refuse, taking, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { Effect, Schema } from 'effect'
import { answered, bodyAs, refused } from './answers.ts'
import { keyOf } from './caller.ts'
import type { Doors } from './doors.ts'
import { movesText } from './moving-pages.ts'

const word = Schema.String.check(Schema.isMaxLength(300))
const NewWorkspace = taking({ name: word, zone: byDefault(word, 'UTC') }),
  Named = taking({ name: word }),
  NewOwner = taking({ person: word })

const used = (now: number, most: number | null): { readonly used: number; readonly most?: number } => ({
  used: now,
  ...(most === null ? {} : { most }),
})
type Known = Exclude<Awaited<ReturnType<Doors['settings']['me']>>, Refusal>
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
export function peopleRoutes(doors: Doors): Hono {
  const app = new Hono(),
    { settings, origin } = doors
  const as = <T>(
    c: Context,
    run: (key: string) => Effect.Effect<T | Refusal, Trouble>,
    show: (value: T) => unknown = (value) => value,
  ): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      const key = keyOf(c, doors),
        value = isRefusal(key) ? key : yield* run(key)
      return isRefusal(value) ? refused(c, value) : answered(c, show(value))
    })
  const taking = <A, T>(
    c: Context,
    schema: Schema.Codec<A, unknown>,
    run: (key: string, asked: A) => Effect.Effect<T | Refusal, Trouble>,
    show?: (value: T) => unknown,
  ): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      return yield* as(
        c,
        (key) =>
          Effect.gen(function* () {
            const asked = yield* bodyAs(c, schema)
            return isRefusal(asked) ? asked : yield* run(key, asked)
          }),
        show,
      )
    })

  app.get('/v1/me', (c) => as(c, settings.me.bind(settings), (me) => shownMe(doors, me)))
  app.get('/v1/organisation', (c) =>
    as(c, settings.planAndUse.bind(settings), (its) => ({
      ...(its.plan === null ? {} : { plan: its.plan }),
      ...(its.ends_at === null ? {} : { endsAt: its.ends_at.toISOString() }),
      files: used(its.files, its.most_files),
      agentWork: used(its.agent_work, its.most_agent_work),
    })),
  )
  app.post('/v1/organisation/delete', (c) =>
    taking(
      c,
      Named,
      (key, { name }) => settings.deleteOrganisation(key, name, doors.now()),
      ({ until }) => ({ status: 'done', until: until.toISOString(), bringBack: `${origin}/organisation/back` }),
    ),
  )
  app.get('/v1/people', (c) => as(c, settings.people.bind(settings), (people) => ({ people })))
  app.get('/v1/access/:id', (c) => as(c, (key) => settings.access(key, c.req.param('id'))))
  app.get('/v1/approvals/:id', (c) =>
    as(
      c,
      (key) => settings.approval(key, c.req.param('id')),
      ({ state, shows, asked_by: askedBy, app_name: name, kind, ends_at: ends }) => ({
        state,
        ...shows,
        askedBy,
        ...(kind === 'web' ? {} : { app: name }),
        endsAt: ends.toISOString(),
      }),
    ),
  )

  app.post('/v1/workspaces', (c) =>
    taking(c, NewWorkspace, (key, { name, zone }) => settings.addWorkspace(key, name, zone)),
  )
  app.get('/v1/ownerless', (c) => as(c, settings.ownerless.bind(settings), (files) => ({ files })))
  app.post('/v1/ownerless/:id', (c) =>
    taking(c, NewOwner, (key, { person }) => settings.giveOwner(key, c.req.param('id'), person)),
  )
  app.all('/v1/*', (c) => refused(c, refuse('not_found', 'There is nothing at this address')))
  return app
}
