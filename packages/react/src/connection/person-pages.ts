import { Effect, Schema } from 'effect'
import { byDefault, giving, roles, type Role } from '@office/core'
import type { Calls } from './calls.ts'
import type { Work } from './page-runner.ts'

const Organisation = giving({ id: Schema.String, name: Schema.String })
const Someone = giving({ id: Schema.String, name: Schema.String, colour: Schema.String })
const MeReply = giving({
  person: Someone,
  organisation: Organisation,
  session: Schema.optional(Schema.String),
  administrator: Schema.Boolean,
  mayBeShared: byDefault(Schema.Boolean, true),
  peopleFrom: byDefault(Schema.Literals(['access', 'host', 'me']), 'access'),
  everyone: byDefault(Schema.String, ''),
  generation: Schema.String,
  myFiles: Schema.optional(Schema.String),
  onlyReads: Schema.optional(Schema.Boolean),
  notice: Schema.optional(Schema.String),
})
const PlacesReply = giving({
  places: Schema.Array(giving({ ...Organisation.schema.fields, kind: Schema.String })),
  holds: Schema.optional(Schema.String),
})
const Used = giving({ used: Schema.Finite, most: Schema.optional(Schema.Finite) })
const PlanReply = giving({
  plan: Schema.optional(Schema.String),
  endsAt: Schema.optional(Schema.String),
  files: Used,
  agentWork: Used,
})
const PeopleReply = giving({
  people: Schema.Array(
    giving({ ...Someone.schema.fields, principal: Schema.String, administrator: Schema.optional(Schema.Boolean) }),
  ),
})
const AccessReply = giving({
  restricted: Schema.optional(Schema.Boolean),
  people: Schema.Array(
    giving({
      id: Schema.String,
      name: Schema.String,
      kind: Schema.optional(Schema.String),
      role: Schema.Literals(roles),
      from: Schema.optional(Schema.String),
    }),
  ),
})
const ConnectingReply = giving({
  address: Schema.String,
  page: Schema.NullOr(Schema.String),
  key: Schema.NullOr(Schema.String),
})
const OwnerlessReply = giving({ files: Schema.Array(giving({ id: Schema.String, title: Schema.String })) })
const ApprovalReply = giving({
  state: Schema.String,
  says: Schema.String,
  askedBy: Schema.optional(Schema.String),
  app: Schema.optional(Schema.String),
  items: Schema.Array(giving({ name: Schema.String, detail: Schema.String })),
  endsAt: Schema.optional(Schema.String),
})
const Done = Schema.Unknown

export type Organisation = typeof Organisation.Type
export type Me = typeof MeReply.Type
export type Place = (typeof PlacesReply.Type)['places'][number]
export type PlanAndUse = typeof PlanReply.Type
export type People = typeof PeopleReply.Type
export type Access = typeof AccessReply.Type
export type Connecting = typeof ConnectingReply.Type
export type Ownerless = (typeof OwnerlessReply.Type)['files'][number]
export interface ApprovalShown {
  readonly id: string
  readonly state: string
  readonly says: string
  readonly askedBy: string | undefined
  readonly app: string | undefined
  readonly items: readonly { readonly name: string; readonly detail: string }[]
}
export type { Role }

export class PersonPages {
  readonly #calls: Calls
  constructor(calls: Calls) {
    this.#calls = calls
  }

  readonly me: Work<Me | undefined> = Effect.suspend(() => this.#get('/v1/me', MeReply)).pipe(
    Effect.catchTag('Failure', (failure) =>
      failure.reason === 'signed_out' || failure.reason === 'no_session'
        ? Effect.succeed(undefined)
        : Effect.fail(failure),
    ),
  )
  readonly ticket: Work<string> = Effect.suspend(() =>
    this.#post('/v1/ticket', {}, giving({ ticket: Schema.String })),
  ).pipe(Effect.map(({ ticket }) => ticket))
  readonly places: Work<readonly Place[]> = Effect.suspend(() => this.#whereabouts('/v1/places')).pipe(
    Effect.map(({ places }) => places),
  )
  readonly holds = (file: string): Work<string | undefined> =>
    Effect.map(this.#whereabouts(`/v1/places?file=${encodeURIComponent(file)}`), ({ holds }) => holds)
  readonly workIn = (place: string): Work => Effect.asVoid(this.#post('/v1/places', { id: place }, Done))
  readonly signOut: Work = Effect.suspend(() =>
    Effect.asVoid(this.#calls.send({ method: 'POST', path: '/access/signout' })),
  )

  readonly planAndUse: Work<PlanAndUse> = Effect.suspend(() => this.#get('/v1/organisation', PlanReply))
  readonly people: Work<People> = Effect.suspend(() => this.#get('/v1/people', PeopleReply))
  readonly makeWorkspace = (name: string): Work<string> =>
    Effect.suspend(() => {
      const asked = { name, zone: Intl.DateTimeFormat().resolvedOptions().timeZone },
        made = giving({ id: Schema.String })
      return this.#post('/v1/workspaces', { ...asked, changeId: this.#calls.freshChangeId() }, made).pipe(
        Effect.catchIf(
          ({ reason }) => reason === 'invalid',
          () => this.#post('/v1/workspaces', asked, made, true),
        ),
      )
    }).pipe(Effect.map(({ id }) => id))
  readonly access = (id: string): Work<Access> => this.#get(`/v1/access/${encodeURIComponent(id)}`, AccessReply)
  readonly connecting: Work<Connecting> = Effect.suspend(() => this.#get('/v1/connecting', ConnectingReply))
  readonly ownerless: Work<readonly Ownerless[]> = Effect.suspend(() =>
    this.#get('/v1/ownerless', OwnerlessReply),
  ).pipe(Effect.map(({ files }) => files))
  readonly giveOwner = (id: string, person: string): Work =>
    Effect.asVoid(this.#post(`/v1/ownerless/${encodeURIComponent(id)}`, { person }, Done))
  readonly approval = (id: string): Work<ApprovalShown> =>
    Effect.map(
      this.#get(`/v1/approvals/${encodeURIComponent(id)}`, ApprovalReply),
      ({ state, says, askedBy, app, items }) => ({ id, state, says, askedBy, app, items }),
    )

  readonly #whereabouts = (path: string): Work<typeof PlacesReply.Type> =>
    Effect.catchTag(this.#get(path, PlacesReply), 'Failure', (failure) =>
      failure.reason === 'signed_out' ? Effect.succeed({ places: [] }) : Effect.fail(failure),
    )
  readonly #get = <Reply>(path: string, schema: Schema.Codec<Reply, unknown>): Work<Reply> =>
    Effect.flatMap(this.#calls.send({ method: 'GET', path }), (answer) => this.#calls.read(answer, schema))
  readonly #post = <Reply>(
    path: string,
    body: Readonly<Record<string, string | boolean>>,
    schema: Schema.Codec<Reply, unknown>,
    makesNewEachTime = false,
  ): Work<Reply> =>
    Effect.flatMap(this.#calls.send({ method: 'POST', path, body: JSON.stringify(body), makesNewEachTime }), (answer) =>
      this.#calls.read(answer, schema),
    )
}
