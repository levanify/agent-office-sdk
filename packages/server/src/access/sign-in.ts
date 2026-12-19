import { isRefusal, refuse, type Refusal } from '@office/core'
import { door, type Arrived } from '../store/together/door.ts'
import { ending, type ClosedOne } from '../store/together/ending.ts'
import { DoorShut, freshId, type Database, type Entered, type Transaction } from '../store/together/transaction.ts'
import { hashPassword, isPassword } from './password.ts'
import { whyShut } from './why-shut.ts'

export type { Entered }
export interface Confirmed { readonly issuer: string; readonly subject: string; readonly email: string; readonly emailChecked: boolean; readonly name: string }
export interface Arriving { readonly arrival: string; readonly organisations: readonly { readonly id: string; readonly name: string }[] }
export interface Started { readonly key: string; readonly endsAt: Date }
export type Founded = (tx: Transaction, organisation: string) => Promise<void>
const local = 'local', taken = 'There is an account with this email address. Sign in with it'
const firstOf = <T>(row: T | undefined): T => { if (row === undefined) throw new Error('The database gave nothing back'); return row }
async function orRefuse<T>(go: () => Promise<T>, reasons: Readonly<Record<string, string>>): Promise<T | Refusal> {
  try { return await go() } catch (error) {
    const message = error instanceof DoorShut ? reasons[error.reason] : undefined, shut = whyShut(error, new Date())
    if (shut?.refused === 'closed') return shut
    if (message !== undefined) return refuse('not_allowed', message)
    if (shut === undefined) throw error
    return shut
  }
}

export class SignIn {
  readonly #database: Database
  readonly #founded: Founded
  constructor(database: Database, founded: Founded = () => Promise.resolve()) { this.#database = database; this.#founded = founded }

  arrive(who: Confirmed): Promise<Arriving> {
    return this.#database.atTheDoor(async (tx) => {
      const { key } = firstOf(await tx.one(door.arrive, { issuer: who.issuer, subject: who.subject, email: who.email, checked: who.emailChecked, name: who.name, app: 'web', appName: 'Agent Office' }))
      return { arrival: key, organisations: await tx.all(door.organisations, { arrival: key }) }
    })
  }
  async withPassword(email: string, password: string): Promise<Arriving | Refusal> {
    const kept = await this.#database.atTheDoor((tx) => tx.one(door.passwordOf, { email }))
    if (!(await isPassword(password, kept)) || kept === undefined) return refuse('not_allowed', 'This email address and password do not belong together')
    return this.arrive({ issuer: local, subject: kept.subject, email, emailChecked: true, name: email })
  }
  async newPassword(key: string, email: string, name: string, password: string): Promise<Arriving | Refusal> {
    if (password.length < 12) return refuse('invalid', 'A password needs at least 12 characters')
    const subject = freshId('p'), hashed = await hashPassword(password)
    const made = await orRefuse(() => this.#database.atTheDoor((tx) => tx.tell(door.setPassword, { key, email, subject, salt: hashed.salt, hash: hashed.hash })),
      { not_found: 'This link was used already, or it has ended', taken })
    return isRefusal(made) ? made : this.arrive({ issuer: local, subject, email, emailChecked: true, name })
  }
  async signUp({ email, name, subject, salt, hash }: { readonly email: string; readonly name: string; readonly subject: string; readonly salt: string; readonly hash: string }): Promise<Arriving | Refusal> {
    const made = await orRefuse(() => this.#database.atTheDoor((tx) => tx.tell(door.signUp, { email, subject, salt, hash })), { taken })
    return isRefusal(made) ? made : this.arrive({ issuer: local, subject, email, emailChecked: true, name })
  }
  closed(arrival: string): Promise<readonly ClosedOne[]> { return this.#database.atTheDoor((tx) => tx.all(ending.closedOf, { arrival })) }
  bringBack(arrival: string, organisation: string, at: Date): Promise<true | Refusal> {
    return orRefuse(() => this.#database.atTheDoor(async (tx): Promise<true> => { await tx.tell(ending.bringBack, { arrival, organisation, at }); return true }), { not_found: 'This organisation cannot be brought back by you, or not any more' })
  }
  organisations(arrival: string): Promise<Arriving['organisations']> { return this.#database.atTheDoor((tx) => tx.all(door.organisations, { arrival })) }
  choose(arrival: string, organisation: string): Promise<Arrived | Refusal> {
    return orRefuse(() => this.#database.atTheDoor(async (tx) => {
        await tx.tell(door.choose, { arrival, organisation })
        return firstOf(await tx.one(door.arrived, { arrival }))
      }), { not_a_member: 'You do not belong to this organisation, or this page is too old. Sign in again' })
  }
  arrived(arrival: string): Promise<Arrived | undefined> { return this.#database.atTheDoor((tx) => tx.one(door.arrived, { arrival })) }
  start(arrival: string, confirmed: string): Promise<Started | Refusal> {
    return orRefuse(async () => {
      const { key, ends_at } = firstOf(await this.#database.atTheDoor((tx) => tx.one(door.start, { arrival, confirmed })))
      return { key, endsAt: ends_at }
    }, { changed_since: 'This page does not say any more what will happen. Open it again', no_session: 'This page was used already, or it is too old' })
  }
  foundOrganisation(arrival: string, name: string): Promise<string | Refusal> {
    return orRefuse(() => this.#database.atTheDoor(async (tx) => {
        const { id } = firstOf(await tx.one(door.foundOrganisation, { arrival, name }))
        await this.#founded(tx, id)
        return id
      }), { no_session: 'This page is too old. Sign in again' })
  }
  invitation(invite: string): Promise<{ readonly organisation: string; readonly email: string } | undefined> { return this.#database.atTheDoor((tx) => tx.one(door.invitation, { invite })) }
  acceptInvite(arrival: string, invite: string): Promise<string | Refusal> {
    return orRefuse(async () => firstOf(await this.#database.atTheDoor((tx) => tx.one(door.acceptInvite, { arrival, invite }))).id,
      { not_found: 'This invitation is for another email address, was used already, or has ended', belongs_elsewhere: 'You belong to another organisation on this server already. Ask for an invitation to another email address', no_session: 'This page is too old. Sign in again' })
  }
  askFor(web: string, wants: { readonly app: string; readonly appName: string; readonly kind: 'agent' | 'application'; readonly onlyReads: boolean; readonly resource: string; readonly days: number }): Promise<{ readonly arrival: string; readonly says: Arrived } | Refusal> {
    return orRefuse(() => this.#database.atTheDoor(async (tx) => {
        const { key } = firstOf(await tx.one(door.askFor, { web, ...wants }))
        return { arrival: key, says: firstOf(await tx.one(door.arrived, { arrival: key })) }
      }), { no_session: 'Sign in again', only_in_our_app: 'Only a person who is signed in to our own app can make a key or connect an app. If your own server signs people in, let it ask for the key of an agent in the message that it signs' })
  }
  async firstKey(): Promise<string | undefined> { return (await this.#database.atTheDoor((tx) => tx.one(door.firstKey, {})))?.key ?? undefined }
}
