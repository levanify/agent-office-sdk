import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import type { Context } from 'hono'
import { deleteCookie, getCookie, setCookie } from 'hono/cookie'
import type { Doors } from './doors.ts'

const isSecure = (doors: Doors): boolean => doors.origin.startsWith('https:')
const cookieOf = (doors: Doors): string => (isSecure(doors) ? '__Host-office' : 'office')
const bearerOf = (c: Context): string | undefined => /^Bearer ([\w-]{20,200})$/i.exec(c.req.header('authorization') ?? '')?.[1]
export const bearerKey = bearerOf
export const cookieKey = (c: Context, doors: Doors): string | undefined => getCookie(c, cookieOf(doors))
export const keyOf = (c: Context, doors: Doors): string | Refusal => bearerOf(c) ?? cookieKey(c, doors) ?? refuse('no_session', 'Sign in first')
export function keepKey(c: Context, doors: Doors, key: string, ends: Date): void {
  setCookie(c, cookieOf(doors), key, { httpOnly: true, secure: isSecure(doors), sameSite: 'Lax', path: '/', expires: ends })
}
export const forgetKey = (c: Context, doors: Doors): void => { deleteCookie(c, cookieOf(doors), { path: '/', secure: isSecure(doors) }) }
export const isKnownOrigin = (doors: Doors, origin: string): boolean => origin === doors.origin || doors.alsoFrom.includes(origin)
export function comesFromElsewhere(c: Context, doors: Doors): Refusal | undefined {
  if (['GET', 'HEAD', 'OPTIONS'].includes(c.req.method) || bearerOf(c) !== undefined) return undefined
  const origin = c.req.header('origin'), site = c.req.header('sec-fetch-site')
  if (origin === undefined ? site === undefined && cookieKey(c, doors) === undefined : isKnownOrigin(doors, origin)) return undefined
  return refuse('not_allowed', 'This request came from another website, so nothing was done')
}
const peer = z.object({ peerAddress: z.string() })
export function addressOf(c: Context, { addressHeader }: Doors): string {
  const said = addressHeader === undefined ? undefined : c.req.header(addressHeader)?.split(',').at(-1)?.trim()
  return said !== undefined && said !== '' ? said : peer.safeParse(c.env).data?.peerAddress ?? ''
}
export function asksTooMuch(c: Context, doors: Doors): boolean {
  const key = bearerOf(c) ?? cookieKey(c, doors), holder = key === undefined ? undefined : doors.desk.database.holderOf(key), { pace } = doors
  if (key !== undefined && !pace.isWithin('key', key)) return true
  if (key === undefined || holder === undefined) {
    if (key !== undefined) pace.owes(key)
    return !pace.isWithin('addressWithoutKey', addressOf(c, doors))
  }
  const count = pace.withWhatWasOwed(key)
  return ![pace.isWithin('person', `${holder.organisation} ${holder.person}`, count), pace.isWithin('organisation', holder.organisation, count, holder.requests)].every((is) => is)
}
