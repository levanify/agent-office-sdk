import { Schema } from 'effect'
import { byDefault, giving, roles, type Role } from '@office/core'
import type { Calls } from './calls.ts'
import { failureFrom } from './failure.ts'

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

  readonly me = async (): Promise<Me | undefined> => {
    try {
      return await this.#get('/v1/me', MeReply)
    } catch (error) {
      if (failureFrom(error).reason === 'signed_out' || failureFrom(error).reason === 'no_session') return undefined
      throw error
    }
  }
  readonly ticket = async (): Promise<string> =>
    (await this.#post('/v1/ticket', {}, giving({ ticket: Schema.String }))).ticket
  readonly places = async (): Promise<readonly Place[]> => (await this.#whereabouts('/v1/places')).places
  readonly holds = async (file: string): Promise<string | undefined> =>
    (await this.#whereabouts(`/v1/places?file=${encodeURIComponent(file)}`)).holds
  readonly workIn = async (place: string): Promise<void> => {
    await this.#post('/v1/places', { id: place }, Done)
  }
  readonly signOut = async (): Promise<void> => {
    await this.#calls.send({ method: 'POST', path: '/access/signout' })
  }

  readonly planAndUse = (): Promise<PlanAndUse> => this.#get('/v1/organisation', PlanReply)
  readonly people = (): Promise<People> => this.#get('/v1/people', PeopleReply)
  readonly makeWorkspace = async (name: string): Promise<string> =>
    (
      await this.#post(
        '/v1/workspaces',
        { name, zone: Intl.DateTimeFormat().resolvedOptions().timeZone },
        giving({ id: Schema.String }),
      )
    ).id
  readonly access = (id: string): Promise<Access> => this.#get(`/v1/access/${encodeURIComponent(id)}`, AccessReply)
  readonly connecting = (): Promise<Connecting> => this.#get('/v1/connecting', ConnectingReply)
  readonly ownerless = async (): Promise<readonly Ownerless[]> =>
    (await this.#get('/v1/ownerless', OwnerlessReply)).files
  readonly giveOwner = async (id: string, person: string): Promise<void> => {
    await this.#post(`/v1/ownerless/${encodeURIComponent(id)}`, { person }, Done)
  }
  readonly approval = async (id: string): Promise<ApprovalShown> => {
    const { state, says, askedBy, app, items } = await this.#get(
      `/v1/approvals/${encodeURIComponent(id)}`,
      ApprovalReply,
    )
    return { id, state, says, askedBy, app, items }
  }

  async #whereabouts(path: string): Promise<typeof PlacesReply.Type> {
    try {
      return await this.#get(path, PlacesReply)
    } catch (error) {
      if (failureFrom(error).reason === 'signed_out') return { places: [] }
      throw error
    }
  }
  async #get<Schema extends Schema.Codec<unknown, unknown>>(path: string, schema: Schema): Promise<Schema['Type']> {
    return this.#calls.read(await this.#calls.send({ method: 'GET', path }), schema)
  }
  async #post<Schema extends Schema.Codec<unknown, unknown>>(
    path: string,
    body: Readonly<Record<string, string | boolean>>,
    schema: Schema,
  ): Promise<Schema['Type']> {
    return this.#calls.read(await this.#calls.send({ method: 'POST', path, body: JSON.stringify(body) }), schema)
  }
}
