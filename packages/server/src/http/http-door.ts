import { Effect } from 'effect'
import { refuse } from '@office/core'
import { Hono, type Context, type Next } from 'hono'
import { actionRoutes } from './action-routes.ts'
import { refused } from './answers.ts'
import { accessRoutes } from './access-routes.ts'
import { closingPages } from './closing-pages.ts'
import { movingPages } from './moving-pages.ts'
import { asksTooMuch, comesFromElsewhere, isKnownOrigin } from './caller.ts'
import type { Doors } from './doors.ts'
import { fileRoutes } from './file-routes.ts'
import { passwordRoutes } from './password-routes.ts'
import { peopleRoutes } from './people-routes.ts'
import { sharingRoutes } from './sharing-routes.ts'

const forAnybody = /^\/(mcp|\.well-known\/.*|v1\/description)$/
const headers =
  'x-office-version, deprecation, sunset, x-office-revision, x-office-generation, x-office-title, x-office-role, x-office-owner-controls, x-office-signed, x-office-uploaded, x-office-pages, content-disposition, mcp-session-id, mcp-protocol-version, www-authenticate'
export function httpDoor(doors: Doors, more: (app: Hono) => void): Hono {
  const app = new Hono()
  app.use('*', (c: Context, next: Next) =>
    Effect.gen(function* () {
      const origin = c.req.header('origin'),
        open = forAnybody.test(c.req.path)
      if (c.req.method === 'OPTIONS' && origin !== undefined && (open || isKnownOrigin(doors, origin)))
        c.res = new Response(null, { status: 204 })
      else {
        const no = c.req.url.includes('%00')
          ? refuse('invalid', 'An address cannot hold the character zero')
          : asksTooMuch(c, doors)
            ? refuse('too_many', 'This is too much at once. Wait a minute')
            : open
              ? undefined
              : comesFromElsewhere(c, doors)
        if (no === undefined) yield* Effect.promise(() => next())
        else c.res = refused(c, no)
      }
      const set = (name: string, value: string): void => {
        if (!c.res.headers.has(name)) c.res.headers.set(name, value)
      }
      set('x-content-type-options', 'nosniff')
      set('referrer-policy', 'same-origin')
      set('cache-control', 'no-store')
      set('content-security-policy', "default-src 'none'; frame-ancestors 'none'; sandbox")
      set('cross-origin-opener-policy', 'same-origin')
      set('cross-origin-resource-policy', origin === undefined ? 'same-origin' : 'cross-origin')
      if (doors.origin.startsWith('https:')) set('strict-transport-security', 'max-age=31536000; includeSubDomains')
      c.res.headers.append('vary', 'Origin')
      if (origin === undefined || (!open && !isKnownOrigin(doors, origin))) return
      c.res.headers.set('access-control-allow-origin', open ? '*' : origin)
      if (!open) c.res.headers.set('access-control-allow-credentials', 'true')
      c.res.headers.set('access-control-allow-methods', 'GET, POST, PUT, DELETE, OPTIONS')
      c.res.headers.set(
        'access-control-allow-headers',
        'authorization, content-type, mcp-session-id, mcp-protocol-version, last-event-id, x-office-version, x-office-connection, x-office-organisation',
      )
      c.res.headers.set('access-control-expose-headers', headers)
      c.res.headers.set('access-control-max-age', '600')
    }),
  )
  app.onError((error, c) => {
    doors.report(error)
    return doors.mayTryAgain(error)
      ? refused(c, refuse('again', 'We could not finish this just now. Send the same again, with the same changeId'))
      : refused(
          c,
          refuse(
            'server',
            'Something went wrong on our side, and we have noted it. Look at the file before you go on. Sending the same again with the same changeId never does it twice',
          ),
        )
  })
  app.get('/health', (c) =>
    Effect.gen(function* () {
      yield* doors.desk.database.stillThere()
      return c.json({ status: 'done', version: doors.version })
    }),
  )
  for (const routes of [
    accessRoutes(doors),
    sharingRoutes(doors),
    closingPages(doors),
    movingPages(doors),
    fileRoutes(doors),
    passwordRoutes(doors),
    actionRoutes(doors),
  ])
    app.route('/', routes)
  more(app)
  app.route('/', peopleRoutes(doors))
  app.notFound((c) => refused(c, refuse('not_found', 'There is nothing at this address')))
  return app
}
