import { refuse, type Refusal } from '@office/core'
import { getConnInfo } from '@hono/node-server/conninfo'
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
export const addressOf = (c: Context): string => ('incoming' in c.env ? getConnInfo(c).remote.address ?? '' : '')
