import { httpApp, webHandler, type Ask, type Route } from '@agent-kit/product/effect'
import { Effect } from 'effect'
import { refuse } from '@office/core'
import { actionRoutes } from './action-routes.ts'
import { json, refused } from './answers.ts'
import { accessRoutes } from './access-routes.ts'
import { closingPages } from './closing-pages.ts'
import { movingPages } from './moving-pages.ts'
import { asksTooMuch, comesFromElsewhere, isKnownOrigin } from './caller.ts'
import type { Doors } from './doors.ts'
import { fileRoutes } from './file-routes.ts'
import { passwordRoutes } from './password-routes.ts'
import { peopleRoutes } from './people-routes.ts'
import { everyMethod, get, nothingHere, routeOf, type Page } from './route.ts'
import { sharingRoutes } from './sharing-routes.ts'
import { atOnce } from '../store/db/running.ts'

const forAnybody = /^\/(mcp|\.well-known\/.*|v1\/description)$/
const headers =
  'x-office-version, deprecation, sunset, x-office-revision, x-office-generation, x-office-title, x-office-role, x-office-owner-controls, x-office-signed, x-office-uploaded, x-office-pages, content-disposition, mcp-session-id, mcp-protocol-version, www-authenticate'
const askedFor =
  'authorization, content-type, mcp-session-id, mcp-protocol-version, last-event-id, x-office-version, x-office-connection, x-office-organisation'

const before =
  (doors: Doors) =>
  (ask: Ask): Effect.Effect<Response | null> =>
    Effect.sync(() => {
      const origin = ask.header('origin'),
        open = forAnybody.test(ask.url.pathname)
      if (ask.request.method === 'OPTIONS' && origin !== undefined && (open || isKnownOrigin(doors, origin)))
        return new Response(null, { status: 204 })
      const no = ask.request.url.includes('%00')
        ? refuse('invalid', 'An address cannot hold the character zero')
        : asksTooMuch(ask, doors)
          ? refuse('too_many', 'This is too much at once. Wait a minute')
          : open
            ? undefined
            : comesFromElsewhere(ask, doors)
      return no === undefined ? null : refused(no)
    })
const after =
  (doors: Doors) =>
  (answer: Response, ask: Ask): Response => {
    const origin = ask.header('origin'),
      open = forAnybody.test(ask.url.pathname),
      set = (name: string, value: string): void => {
        if (!answer.headers.has(name)) answer.headers.set(name, value)
      }
    set('x-content-type-options', 'nosniff')
    set('referrer-policy', 'same-origin')
    set('cache-control', 'no-store')
    set('content-security-policy', "default-src 'none'; frame-ancestors 'none'; sandbox")
    set('cross-origin-opener-policy', 'same-origin')
    set('cross-origin-resource-policy', origin === undefined ? 'same-origin' : 'cross-origin')
    if (doors.origin.startsWith('https:')) set('strict-transport-security', 'max-age=31536000; includeSubDomains')
    answer.headers.append('vary', 'Origin')
    if (origin === undefined || (!open && !isKnownOrigin(doors, origin))) return answer
    answer.headers.set('access-control-allow-origin', open ? '*' : origin)
    if (!open) answer.headers.set('access-control-allow-credentials', 'true')
    answer.headers.set('access-control-allow-methods', 'GET, POST, PUT, DELETE, OPTIONS')
    answer.headers.set('access-control-allow-headers', askedFor)
    answer.headers.set('access-control-expose-headers', headers)
    answer.headers.set('access-control-max-age', '600')
    return answer
  }

export interface Listed {
  readonly method: string
  readonly path: string
}
export interface HttpDoor {
  readonly routes: readonly Listed[]
  readonly fetch: (request: Request, peer?: string) => Promise<Response>
}
const listed = ({ method, path }: Page): readonly Listed[] =>
  method === everyMethod
    ? [{ method: 'ALL', path }]
    : (typeof method === 'string' ? [method] : method).map((one) => ({ method: one, path }))

export const httpDoor = (doors: Doors, more: readonly Page[]): HttpDoor => {
  const pages: readonly Page[] = [
      get('/health', () =>
        Effect.as(doors.desk.database.stillThere(), json({ status: 'done', version: doors.version })),
      ),
      ...accessRoutes(doors),
      ...sharingRoutes(doors),
      ...closingPages(doors),
      ...movingPages(doors),
      ...fileRoutes(doors),
      ...passwordRoutes(doors),
      ...actionRoutes(doors),
      ...more,
      ...peopleRoutes(doors),
    ],
    routes: readonly Route[] = pages.map(routeOf(doors))
  const fetch = atOnce(
    webHandler(
      httpApp({
        routes,
        before: before(doors),
        after: after(doors),
        missing: () => Effect.sync(nothingHere),
        maxBytes: Number.POSITIVE_INFINITY,
      }),
    ),
  )
  return { routes: pages.flatMap(listed), fetch }
}
