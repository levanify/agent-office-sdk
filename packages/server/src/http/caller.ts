import { readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import type { Context } from 'hono'
import { getCookie, setCookie } from 'hono/cookie'
import { keyFrom } from '../access/visitors.ts'
import type { Doors } from './doors.ts'

const isSecure = ({ origin }: Doors): boolean => origin.startsWith('https:')
const placeCookie = (doors: Doors): string => (isSecure(doors) ? '__Host-office-in' : 'office-in')
export const placeHeader = 'x-office-organisation'
const bearerOf = (c: Context): string | undefined => {
  const said = c.req.header('authorization')
  return said !== undefined && /^Bearer \S{8,8000}$/i.test(said) ? said : undefined
}
const placeOf = (c: Context, doors: Doors): string | undefined =>
  c.req.header(placeHeader) ?? getCookie(c, placeCookie(doors))
export function bearerKey(c: Context, doors: Doors): string | undefined {
  const authorization = bearerOf(c)
  return authorization === undefined ? undefined : keyFrom({ authorization, place: placeOf(c, doors) })
}
export function cookieKey(c: Context, doors: Doors): string | undefined {
  const cookie = c.req.header('cookie')
  return cookie === undefined ? undefined : keyFrom({ cookie, place: placeOf(c, doors) })
}
export const keyOf = (c: Context, doors: Doors): string | Refusal =>
  bearerKey(c, doors) ?? cookieKey(c, doors) ?? refuse('no_session', 'Sign in first')
export function keepPlace(c: Context, doors: Doors, place: string): void {
  setCookie(c, placeCookie(doors), place, {
    httpOnly: true,
    secure: isSecure(doors),
    sameSite: 'Lax',
    path: '/',
    maxAge: 31_536_000,
  })
}
export const toSignIn = (c: Context, at: string): Response =>
  c.redirect(`/access/signin?${new URLSearchParams({ return: at }).toString()}`, 303)
export const isKnownOrigin = (doors: Doors, origin: string): boolean =>
  origin === doors.origin || doors.alsoFrom.includes(origin)
export function comesFromElsewhere(c: Context, doors: Doors): Refusal | undefined {
  if (['GET', 'HEAD', 'OPTIONS'].includes(c.req.method) || bearerOf(c) !== undefined) return undefined
  const origin = c.req.header('origin'),
    site = c.req.header('sec-fetch-site')
  if (origin === undefined ? site === undefined && c.req.header('cookie') === undefined : isKnownOrigin(doors, origin))
    return undefined
  return refuse('not_allowed', 'This request came from another website, so nothing was done')
}
const peer = Schema.Struct({ peerAddress: Schema.String })
export function addressOf(c: Context, { addressHeader }: Doors): string {
  const said = addressHeader === undefined ? undefined : c.req.header(addressHeader)?.split(',').at(-1)?.trim()
  return said !== undefined && said !== '' ? said : (Result.getOrUndefined(readAs(peer, c.env))?.peerAddress ?? '')
}
export function asksTooMuch(c: Context, doors: Doors): boolean {
  const key = bearerKey(c, doors) ?? cookieKey(c, doors),
    holder = key === undefined ? undefined : doors.desk.database.holderOf(key),
    { pace } = doors
  if (key !== undefined && !pace.isWithin('key', key)) return true
  if (key === undefined || holder === undefined) {
    if (key !== undefined) pace.owes(key)
    return !pace.isWithin('addressWithoutKey', addressOf(c, doors))
  }
  const count = pace.withWhatWasOwed(key)
  return ![
    pace.isWithin('person', `${holder.organisation} ${holder.person}`, count),
    pace.isWithin('organisation', holder.organisation, count, holder.requests),
  ].every((is) => is)
}
