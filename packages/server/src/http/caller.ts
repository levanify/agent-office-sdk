import { refuse, type Refusal } from '@office/core'
import { cookie as cookieFor, type Ask } from '@agent-kit/product/effect'
import { keyFrom } from '../access/visitors.ts'
import { goesTo } from './answers.ts'
import type { Doors } from './doors.ts'

const isSecure = ({ origin }: Doors): boolean => origin.startsWith('https:')
const placeCookie = (doors: Doors): string => (isSecure(doors) ? '__Host-office-in' : 'office-in')
export const placeHeader = 'x-office-organisation'
const bearerOf = (ask: Ask): string | undefined => {
  const said = ask.header('authorization')
  return said !== undefined && /^Bearer \S{8,8000}$/i.test(said) ? said : undefined
}
const placeOf = (ask: Ask, doors: Doors): string | undefined =>
  ask.header(placeHeader) ?? ask.cookie(placeCookie(doors))
export function bearerKey(ask: Ask, doors: Doors): string | undefined {
  const authorization = bearerOf(ask)
  return authorization === undefined ? undefined : keyFrom({ authorization, place: placeOf(ask, doors) })
}
export function cookieKey(ask: Ask, doors: Doors): string | undefined {
  const cookie = ask.header('cookie')
  return cookie === undefined ? undefined : keyFrom({ cookie, place: placeOf(ask, doors) })
}
export const keyOf = (ask: Ask, doors: Doors): string | Refusal =>
  bearerKey(ask, doors) ?? cookieKey(ask, doors) ?? refuse('no_session', 'Sign in first')
export const placeKept = (doors: Doors, place: string): string =>
  cookieFor(placeCookie(doors), place, { secure: isSecure(doors), maxAge: 31_536_000 })
export const toSignIn = (at: string): Response =>
  goesTo(`/access/signin?${new URLSearchParams({ return: at }).toString()}`)
export const isKnownOrigin = (doors: Doors, origin: string): boolean =>
  origin === doors.origin || doors.alsoFrom.includes(origin)
export function comesFromElsewhere(ask: Ask, doors: Doors): Refusal | undefined {
  if (['GET', 'HEAD', 'OPTIONS'].includes(ask.request.method) || bearerOf(ask) !== undefined) return undefined
  const origin = ask.header('origin'),
    site = ask.header('sec-fetch-site')
  if (origin === undefined ? site === undefined && ask.header('cookie') === undefined : isKnownOrigin(doors, origin))
    return undefined
  return refuse('not_allowed', 'This request came from another website, so nothing was done')
}
export function addressOf(ask: Ask, { addressHeader }: Doors): string {
  const said = addressHeader === undefined ? undefined : ask.header(addressHeader)?.split(',').at(-1)?.trim()
  return said !== undefined && said !== '' ? said : (ask.peer ?? '')
}
export function asksTooMuch(ask: Ask, doors: Doors): boolean {
  const key = bearerKey(ask, doors) ?? cookieKey(ask, doors),
    holder = key === undefined ? undefined : doors.desk.database.holderOf(key),
    { pace } = doors
  if (key !== undefined && !pace.isWithin('key', key)) return true
  if (key === undefined || holder === undefined) {
    if (key !== undefined) pace.owes(key)
    return !pace.isWithin('addressWithoutKey', addressOf(ask, doors))
  }
  const count = pace.withWhatWasOwed(key)
  return ![
    pace.isWithin('person', `${holder.organisation} ${holder.person}`, count),
    pace.isWithin('organisation', holder.organisation, count, holder.requests),
  ].every((is) => is)
}
