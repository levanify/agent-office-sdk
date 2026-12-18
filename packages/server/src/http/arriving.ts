import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Context } from 'hono'
import type { Arriving } from '../access/sign-in.ts'
import { whyClosed } from '../access/why-closed.ts'
import { addressOf, keepKey } from './caller.ts'
import type { Doors } from './doors.ts'

export async function withPassword(c: Context, doors: Doors, email: string, password: string): Promise<Arriving | Refusal> {
  const from = addressOf(c, doors), account = email.toLowerCase(), { pace } = doors
  if (!pace.isWithin('signInsToOneAccountFromOneAddress', `${account} ${from}`) || !pace.isWithin('signInsFromOneAddress', from) || !pace.isWithin('signInsToOneAccount', account)) return refuse('too_many', 'Too many tries. Wait a minute')
  return doors.signIn.withPassword(email, password)
}
export interface ClosedHere { readonly id: string; readonly name: string; readonly says: string; readonly mayBringBack: boolean }
export async function closedHere({ signIn }: Doors, arrival: string): Promise<readonly ClosedHere[]> {
  return (await signIn.closed(arrival)).map(({ id, name, closed_for: why, closed_at: at, closed_by: by, administrator }) => ({ id, name, says: whyClosed({ name, why, at, by }), mayBringBack: administrator && why === 'asked' }))
}
export async function broughtBack(c: Context, doors: Doors, arrival: string, organisation: string): Promise<true | Refusal> {
  const back = await doors.signIn.bringBack(arrival, organisation, doors.now())
  return isRefusal(back) ? back : intoOrganisation(c, doors, arrival, organisation)
}
export async function withInvite(doors: Doors, arriving: Arriving, invite: string): Promise<Arriving | Refusal> {
  const joined = await doors.signIn.acceptInvite(arriving.arrival, invite)
  if (isRefusal(joined)) return joined
  return { arrival: arriving.arrival, organisations: await doors.signIn.organisations(arriving.arrival) }
}
export async function intoOrganisation(c: Context, doors: Doors, arrival: string, organisation: string): Promise<true | Refusal> {
  const chosen = await doors.signIn.choose(arrival, organisation)
  if (isRefusal(chosen)) return chosen
  const started = await doors.signIn.start(arrival, chosen.print)
  if (isRefusal(started)) return started
  keepKey(c, doors, started.key, started.endsAt)
  return true
}
export async function foundOne(c: Context, doors: Doors, arrival: string, name: string): Promise<true | Refusal> {
  if (name.trim() === '' || name.length > 100) return refuse('invalid', 'The name of an organisation has 1 to 100 characters')
  const id = await doors.signIn.foundOrganisation(arrival, name.trim())
  return typeof id === 'string' ? intoOrganisation(c, doors, arrival, id) : id
}
