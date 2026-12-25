import { z } from 'zod'
import { giving, roles, type Role } from '@office/core'
import type { Calls } from './calls.ts'
import { failureFrom } from './failure.ts'

const Organisation = giving({ id: z.string(), name: z.string() })
const Someone = giving({ id: z.string(), name: z.string(), colour: z.string() })
const MeReply = giving({
  person: Someone,
  organisation: Organisation,
  session: z.string().optional(),
  administrator: z.boolean(),
  mayBeShared: z.boolean().default(true),
  peopleFrom: z.enum(['access', 'host', 'me']).default('access'),
  everyone: z.string().default(''),
  generation: z.string(),
  myFiles: z.string().optional(),
  onlyReads: z.boolean().optional(),
  notice: z.string().optional(),
})
const PlacesReply = giving({
  places: z.array(giving({ ...Organisation.shape, kind: z.string() })),
  holds: z.string().optional(),
})
const Used = giving({ used: z.number(), most: z.number().optional() })
const PlanReply = giving({ plan: z.string().optional(), endsAt: z.string().optional(), files: Used, agentWork: Used })
const PeopleReply = giving({
  people: z.array(giving({ ...Someone.shape, principal: z.string(), administrator: z.boolean().optional() })),
})
const AccessReply = giving({
  restricted: z.boolean().optional(),
  people: z.array(
    giving({
      id: z.string(),
      name: z.string(),
      kind: z.string().optional(),
      role: z.enum(roles),
      from: z.string().optional(),
    }),
  ),
})
const ConnectingReply = giving({ address: z.string(), page: z.string().nullable(), key: z.string().nullable() })
const OwnerlessReply = giving({ files: z.array(giving({ id: z.string(), title: z.string() })) })
const ApprovalReply = giving({
  state: z.string(),
  says: z.string(),
  askedBy: z.string().optional(),
  app: z.string().optional(),
  items: z.array(giving({ name: z.string(), detail: z.string() })),
  endsAt: z.string().optional(),
})
const Done = z.unknown()

export type Organisation = z.infer<typeof Organisation>
export type Me = z.infer<typeof MeReply>
export type Place = z.infer<typeof PlacesReply>['places'][number]
export type PlanAndUse = z.infer<typeof PlanReply>
export type People = z.infer<typeof PeopleReply>
export type Access = z.infer<typeof AccessReply>
export type Connecting = z.infer<typeof ConnectingReply>
export type Ownerless = z.infer<typeof OwnerlessReply>['files'][number]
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
    (await this.#post('/v1/ticket', {}, giving({ ticket: z.string() }))).ticket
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
        giving({ id: z.string() }),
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

  async #whereabouts(path: string): Promise<z.infer<typeof PlacesReply>> {
    try {
      return await this.#get(path, PlacesReply)
    } catch (error) {
      if (failureFrom(error).reason === 'signed_out') return { places: [] }
      throw error
    }
  }
  async #get<Schema extends z.ZodType>(path: string, schema: Schema): Promise<z.output<Schema>> {
    return this.#calls.read(await this.#calls.send({ method: 'GET', path }), schema)
  }
  async #post<Schema extends z.ZodType>(
    path: string,
    body: Readonly<Record<string, string | boolean>>,
    schema: Schema,
  ): Promise<z.output<Schema>> {
    return this.#calls.read(await this.#calls.send({ method: 'POST', path, body: JSON.stringify(body) }), schema)
  }
}
