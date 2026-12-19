import { isRefusal, refuse, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { z } from 'zod'
import { answered, readAs, refused } from './answers.ts'
import { keyOf } from './caller.ts'
import type { Doors } from './doors.ts'
import { movesText } from './moving-pages.ts'

const keyLasts = 90, word = z.string().max(300)
const NewKey = z.strictObject({ name: word.min(1), onlyReads: z.boolean() }), NewInvite = z.strictObject({ email: word, administrator: z.boolean() }), Administrator = z.strictObject({ administrator: z.boolean() })
const NewSigningKey = z.strictObject({ name: word, publicKey: z.union([z.string().max(10_000), z.record(z.string(), z.unknown())]).optional() })
const NewWorkspace = z.strictObject({ name: word, zone: word.default('UTC') }), Named = z.strictObject({ name: word }), TeamMember = z.strictObject({ person: word, on: z.boolean() }), NewOwner = z.strictObject({ person: word })

const used = (now: number, most: number | null): { readonly used: number; readonly most?: number } => ({ used: now, ...(most === null ? {} : { most }) })
type Known = Exclude<Awaited<ReturnType<Doors['settings']['me']>>, Refusal>
function shownMe({ desk: { keeper: { world: { right } } }, origin }: Doors, { administrators, planEndsAt, move, ...me }: Known): unknown {
  const { organisation: { name }, administrator } = me, its = { organisation: name, administrator, plan_ends_at: planEndsAt }
  const all = [right.notice(its, administrators), move === undefined ? undefined : movesText(name, administrator, move)].filter((one) => one !== undefined)
  return { ...me, mcp: `${origin}/mcp`, onlyReads: right.refusal(right.arrival(), its) !== undefined, ...(all.length === 0 ? {} : { notice: all.join('. ') }) }
}
export function peopleRoutes(doors: Doors): Hono {
  const app = new Hono(), { settings, signIn, origin } = doors
  const as = async <T>(c: Context, run: (key: string) => Promise<T | Refusal>, show: (value: T) => unknown = (value) => value): Promise<Response> => {
    const key = keyOf(c, doors), value = isRefusal(key) ? key : await run(key)
    return isRefusal(value) ? refused(c, value) : answered(c, show(value))
  }
  const taking = async <A, T>(c: Context, schema: z.ZodType<A>, run: (key: string, asked: A) => Promise<T | Refusal>, show?: (value: T) => unknown): Promise<Response> =>
    as(c, async (key) => { const asked = await readAs(c, schema); return isRefusal(asked) ? asked : run(key, asked) }, show)

  app.get('/v1/me', (c) => as(c, settings.me.bind(settings), (me) => shownMe(doors, me)))
  app.get('/v1/organisation', (c) => as(c, settings.planAndUse.bind(settings), (its) => ({
    ...(its.plan === null ? {} : { plan: its.plan }), ...(its.ends_at === null ? {} : { endsAt: its.ends_at.toISOString() }),
    files: used(its.files, its.most_files), people: used(its.people, its.most_people), agentWork: used(its.agent_work, its.most_agent_work),
  })))
  app.post('/v1/organisation/delete', (c) => taking(c, Named, (key, { name }) => settings.deleteOrganisation(key, name, doors.now()), ({ until }) => ({ status: 'done', until: until.toISOString(), bringBack: `${origin}/sign-in` })))
  app.get('/v1/people', (c) => as(c, async (key) => {
    const people = await settings.people(key), teams = await settings.teams(key)
    return isRefusal(people) ? people : isRefusal(teams) ? teams : { people, teams }
  }, ({ people, teams }) => ({ people: people.filter((p) => p.left_at === null).map(({ joined_at: _joined, left_at: _left, ...its }) => its), left: people.filter((p) => p.left_at !== null).map(({ id, name, ...its }) => ({ id, name, ...('email' in its ? { email: its.email } : {}) })), teams: teams.teams, members: teams.members })))
  app.post('/v1/people/:id', (c) => taking(c, Administrator, (key, { administrator }) => settings.setAdministrator(key, c.req.param('id'), administrator)))
  app.delete('/v1/people/:id', (c) => as(c, (key) => settings.removePerson(key, c.req.param('id'))))
  app.post('/v1/people/:id/back', (c) => as(c, (key) => settings.letBack(key, c.req.param('id'))))
  app.get('/v1/access/:id', (c) => as(c, (key) => settings.access(key, c.req.param('id'))))
  app.get('/v1/approvals/:id', (c) => as(c, (key) => settings.approval(key, c.req.param('id')), ({ state, shows, asked_by: askedBy, app_name: name, kind, ends_at: ends }) => ({ state, ...shows, askedBy, ...(kind === 'web' ? {} : { app: name }), endsAt: ends.toISOString() })))

  app.get('/v1/keys', (c) => as(c, settings.sessions.bind(settings), (all) => ({ keys: all.map((s) => ({ id: s.id, name: s.app_name, kind: s.kind, onlyReads: s.only_reads, startedAt: s.started_at.toISOString(), endsAt: s.ends_at.toISOString(), thisOne: s.this })) })))
  app.post('/v1/keys', (c) => taking(c, NewKey, async (key, { name, onlyReads }) => {
    const asked = await signIn.askFor(key, { app: 'key', appName: name, kind: 'agent', onlyReads, resource: '', days: keyLasts })
    return isRefusal(asked) ? asked : signIn.start(asked.arrival, asked.says.print)
  }, ({ key, endsAt }) => ({ key, endsAt: endsAt.toISOString() })))
  app.delete('/v1/keys/:id', (c) => as(c, (key) => settings.endSession(key, c.req.param('id'))))

  app.get('/v1/signing-keys', (c) => as(c, settings.signingKeys.bind(settings), (all) => ({ keys: all.map((k) => ({ id: k.id, name: k.name, algorithm: k.algorithm, madeBy: k.made_by, madeAt: k.made_at.toISOString() })) })))
  app.post('/v1/signing-keys', (c) => taking(c, NewSigningKey, (key, { name, publicKey }) => settings.addSigningKey(key, name, publicKey), ({ id, algorithm, organisation, secret }) => ({ id, algorithm, issuer: organisation, audience: origin, ...(secret === undefined ? {} : { privateKey: secret }) })))
  app.delete('/v1/signing-keys/:id', (c) => as(c, (key) => settings.endSigningKey(key, c.req.param('id'))))

  app.get('/v1/invites', (c) => as(c, settings.invites.bind(settings), (all) => ({ invites: all.map((i) => ({ id: i.id, email: i.email, administrator: i.administrator, endsAt: i.ends_at.toISOString(), ...(i.used_at === null ? {} : { usedAt: i.used_at.toISOString(), usedWith: i.used_issuer ?? '' }) })) })))
  app.post('/v1/invites', (c) => taking(c, NewInvite, async (key, { email, administrator }) => { const made = await settings.invite(key, email.trim(), administrator); return isRefusal(made) ? made : { ...made, email: email.trim() } },
    ({ id, key, email }) => ({ id, url: `${origin}/#${new URLSearchParams({ invite: key, email }).toString()}` })))
  app.delete('/v1/invites/:id', (c) => as(c, (key) => settings.withdrawInvite(key, c.req.param('id'))))

  app.post('/v1/workspaces', (c) => taking(c, NewWorkspace, (key, { name, zone }) => settings.addWorkspace(key, name, zone)))
  app.post('/v1/teams', (c) => taking(c, Named, (key, { name }) => settings.addTeam(key, name)))
  app.post('/v1/teams/:id/members', (c) => taking(c, TeamMember, (key, { person, on }) => settings.putInTeam(key, c.req.param('id'), person, on)))
  app.get('/v1/ownerless', (c) => as(c, settings.ownerless.bind(settings), (files) => ({ files })))
  app.post('/v1/ownerless/:id', (c) => taking(c, NewOwner, (key, { person }) => settings.giveOwner(key, c.req.param('id'), person)))
  app.all('/v1/*', (c) => refused(c, refuse('not_found', 'There is nothing at this address')))
  return app
}
