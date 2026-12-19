import { z } from 'zod'
import { giving, roles, type Role } from '@office/core'
import type { Calls } from './calls.ts'
import { Failure, failureFrom } from './failure.ts'

const Organisation = giving({ id: z.string(), name: z.string() })
const Someone = giving({ id: z.string(), name: z.string(), email: z.string(), colour: z.string() })
const MeReply = giving({ person: Someone, organisation: Organisation, administrator: z.boolean(), generation: z.string(), mcp: z.string().optional(), myFiles: z.string().optional(), onlyReads: z.boolean().optional(), notice: z.string().optional() })
const ArrivalReply = giving({ arrival: z.string().optional(), organisations: z.array(Organisation), closed: z.array(giving({ id: z.string(), name: z.string(), says: z.string(), mayBringBack: z.boolean() })).default([]) })
const Used = giving({ used: z.number(), most: z.number().optional() })
const PlanReply = giving({ plan: z.string().optional(), endsAt: z.string().optional(), files: Used, people: Used, agentWork: Used })
const PeopleReply = giving({ people: z.array(giving({ ...Someone.shape, email: z.string().optional(), administrator: z.boolean().optional() })), teams: z.array(Organisation), members: z.array(giving({ team_id: z.string(), person_id: z.string() })), left: z.array(giving({ id: z.string(), name: z.string(), email: z.string().optional() })).default([]) })
const AccessReply = giving({ restricted: z.boolean().optional(), people: z.array(giving({ id: z.string(), name: z.string(), email: z.string().optional(), kind: z.string().optional(), role: z.enum(roles), from: z.string().optional() })) })
const KeysReply = giving({ keys: z.array(giving({ id: z.string(), name: z.string(), kind: z.string().optional(), onlyReads: z.boolean(), startedAt: z.string().optional(), endsAt: z.string().optional(), thisOne: z.boolean().optional() })) })
const WaysReply = giving({ with: z.array(giving({ name: z.string(), title: z.string(), address: z.string() })), trial: giving({ days: z.number() }).optional() })
const SigningKeysReply = giving({ keys: z.array(giving({ id: z.string(), name: z.string(), madeBy: z.string(), madeAt: z.string() })) })
const NewSigningKey = giving({ id: z.string(), algorithm: z.string(), issuer: z.string(), audience: z.string(), privateKey: z.string().optional() })
const OwnerlessReply = giving({ files: z.array(giving({ id: z.string(), title: z.string() })) })
const NewKeyReply = giving({ key: z.string() })
const InvitesReply = giving({ invites: z.array(giving({ id: z.string(), email: z.string(), administrator: z.boolean(), endsAt: z.string().optional(), usedAt: z.string().optional() })) })
const InviteReply = giving({ url: z.string() })
const ApprovalReply = giving({ state: z.string(), says: z.string(), askedBy: z.string().optional(), app: z.string().optional(), items: z.array(giving({ name: z.string(), detail: z.string() })), endsAt: z.string().optional() })
const Done = z.unknown()

export type Organisation = z.infer<typeof Organisation>
export type Me = z.infer<typeof MeReply>
export type Arrival = z.infer<typeof ArrivalReply>
export type PlanAndUse = z.infer<typeof PlanReply>
export type People = z.infer<typeof PeopleReply>
export type Access = z.infer<typeof AccessReply>
export type Key = z.infer<typeof KeysReply>['keys'][number]
export type Ways = z.infer<typeof WaysReply>
export type Way = Ways['with'][number]
export interface WantsTrial { readonly email: string; readonly name: string; readonly password: string; readonly organisation: string }
export type SigningKey = z.infer<typeof SigningKeysReply>['keys'][number]
export type NewSigningKey = z.infer<typeof NewSigningKey>
export type Ownerless = z.infer<typeof OwnerlessReply>['files'][number]
export type Invite = z.infer<typeof InvitesReply>['invites'][number]
export interface ApprovalShown { readonly id: string; readonly state: string; readonly says: string; readonly askedBy: string | undefined; readonly app: string | undefined; readonly items: readonly { readonly name: string; readonly detail: string }[] }
export type { Role }

export class PersonPages {
  readonly #calls: Calls
  #arrival: string | undefined
  constructor(calls: Calls) { this.#calls = calls }

  readonly me = async (): Promise<Me | undefined> => {
    try { return await this.#get('/v1/me', MeReply) } catch (error) {
      if (failureFrom(error).reason === 'signed_out' || failureFrom(error).reason === 'no_session') return undefined
      throw error
    }
  }
  readonly ticket = async (): Promise<string> => (await this.#post('/v1/ticket', {}, giving({ ticket: z.string() }))).ticket
  readonly signIn = (email: string, password: string): Promise<Arrival> => this.#arrive('/sign-in', { email, password })
  readonly begin = (key: string, email: string, name: string, password: string): Promise<Arrival> => this.#arrive('/sign-in/new', { key, email, name, password })
  readonly askForTrial = async (wants: WantsTrial): Promise<void> => { await this.#post('/sign-in/trial', { ...wants }, Done) }
  readonly openTrial = async (key: string): Promise<void> => { await this.#post('/sign-in/trial/open', { key }, Done) }
  readonly choose = async (organisation: string): Promise<void> => { await this.#post('/sign-in/organisation', { arrival: this.#came(), organisation }, Done) }
  readonly bringBack = async (organisation: string): Promise<void> => { await this.#post('/sign-in/back', { arrival: this.#came(), organisation }, Done) }
  readonly found = async (name: string): Promise<void> => { await this.#post('/sign-in/found', { arrival: this.#came(), name }, Done) }
  readonly signOut = async (): Promise<void> => { await this.#post('/sign-out', {}, Done) }

  readonly planAndUse = (): Promise<PlanAndUse> => this.#get('/v1/organisation', PlanReply)
  readonly people = (): Promise<People> => this.#get('/v1/people', PeopleReply)
  readonly makeWorkspace = async (name: string): Promise<string> => (await this.#post('/v1/workspaces', { name, zone: Intl.DateTimeFormat().resolvedOptions().timeZone }, giving({ id: z.string() }))).id
  readonly makeTeam = async (name: string): Promise<void> => { await this.#post('/v1/teams', { name }, Done) }
  readonly putInTeam = async (team: string, person: string, on: boolean): Promise<void> => { await this.#post(`/v1/teams/${encodeURIComponent(team)}/members`, { person, on }, Done) }
  readonly access = (id: string): Promise<Access> => this.#get(`/v1/access/${encodeURIComponent(id)}`, AccessReply)
  readonly keys = async (): Promise<readonly Key[]> => (await this.#get('/v1/keys', KeysReply)).keys
  readonly makeKey = async (name: string, onlyReads: boolean): Promise<string> => (await this.#post('/v1/keys', { name, onlyReads }, NewKeyReply)).key
  readonly endKey = async (id: string): Promise<void> => { await this.#calls.send({ method: 'DELETE', path: `/v1/keys/${encodeURIComponent(id)}` }) }
  readonly signingKeys = async (): Promise<readonly SigningKey[]> => (await this.#get('/v1/signing-keys', SigningKeysReply)).keys
  readonly makeSigningKey = (name: string): Promise<NewSigningKey> => this.#post('/v1/signing-keys', { name }, NewSigningKey)
  readonly endSigningKey = async (id: string): Promise<void> => { await this.#calls.send({ method: 'DELETE', path: `/v1/signing-keys/${encodeURIComponent(id)}` }) }
  readonly letBack = async (person: string): Promise<void> => { await this.#post(`/v1/people/${encodeURIComponent(person)}/back`, {}, Done) }
  readonly ownerless = async (): Promise<readonly Ownerless[]> => (await this.#get('/v1/ownerless', OwnerlessReply)).files
  readonly giveOwner = async (id: string, person: string): Promise<void> => { await this.#post(`/v1/ownerless/${encodeURIComponent(id)}`, { person }, Done) }
  readonly ways = (): Promise<Ways> => this.#get('/v1/sign-in', WaysReply)
  readonly invites = async (): Promise<readonly Invite[]> => (await this.#get('/v1/invites', InvitesReply)).invites.filter((invite) => invite.usedAt === undefined)
  readonly invite = async (email: string, administrator: boolean): Promise<string> => (await this.#post('/v1/invites', { email, administrator }, InviteReply)).url
  readonly endInvite = async (id: string): Promise<void> => { await this.#calls.send({ method: 'DELETE', path: `/v1/invites/${encodeURIComponent(id)}` }) }
  readonly setAdministrator = async (person: string, on: boolean): Promise<void> => { await this.#post(`/v1/people/${encodeURIComponent(person)}`, { administrator: on }, Done) }
  readonly removePerson = async (person: string): Promise<void> => { await this.#calls.send({ method: 'DELETE', path: `/v1/people/${encodeURIComponent(person)}` }) }
  readonly approval = async (id: string): Promise<ApprovalShown> => {
    const { state, says, askedBy, app, items } = await this.#get(`/v1/approvals/${encodeURIComponent(id)}`, ApprovalReply)
    return { id, state, says, askedBy, app, items }
  }

  async #arrive(path: string, body: Readonly<Record<string, string>>): Promise<Arrival> {
    const arrival = await this.#post(path, body, ArrivalReply)
    this.#arrival = arrival.arrival
    return arrival
  }
  #came(): string {
    if (this.#arrival === undefined) throw new Failure('no_session', 'This page is too old. Sign in again')
    return this.#arrival
  }
  async #get<Schema extends z.ZodType>(path: string, schema: Schema): Promise<z.output<Schema>> { return this.#calls.read(await this.#calls.send({ method: 'GET', path }), schema) }
  async #post<Schema extends z.ZodType>(path: string, body: Readonly<Record<string, string | boolean>>, schema: Schema): Promise<z.output<Schema>> { return this.#calls.read(await this.#calls.send({ method: 'POST', path, body: JSON.stringify(body) }), schema) }
}
