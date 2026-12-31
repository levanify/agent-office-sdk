import { Effect } from 'effect'
import { traceOf } from '@agent-access/client'
import { connectionHeader, contractVersion, isRefusal, versionHeader } from '@office/core'
import { Hono } from 'hono'
import { actionCalled } from '../actions/handlers.ts'
import { unlessShut } from '../access/why-shut.ts'
import { perform } from '../actions/perform.ts'
import { answered, jsonOf, refused, statusOf } from './answers.ts'
import { keyOf } from './caller.ts'
import { describeAll } from './description.ts'
import type { Doors } from './doors.ts'

export function actionRoutes(doors: Doors): Hono {
  const app = new Hono()
  app.get('/v1/description', (c) => {
    c.header('cache-control', 'public, max-age=300')
    return c.json(describeAll(doors.contract, doors.version, doors.types, doors.versions.all))
  })
  app.post('/v1/:action', (c, next) =>
    Effect.gen(function* () {
      const name = actionCalled(c.req.param('action')),
        key = keyOf(c, doors)
      if (name === undefined) {
        yield* Effect.promise(() => next())
        return undefined
      }
      if (isRefusal(key)) return refused(c, key)
      const raw = yield* jsonOf(c),
        spoken = isRefusal(raw)
          ? raw
          : yield* unlessShut(() =>
              Effect.gen(function* () {
                return doors.versions.spoken(yield* doors.whoUses.versionOf(key, c.req.header(versionHeader)))
              }),
            )
      if (isRefusal(spoken)) {
        c.header(versionHeader, contractVersion)
        return refused(c, spoken)
      }
      const answer = yield* perform(
        doors.desk,
        { key, connection: c.req.header(connectionHeader), trace: traceOf(c.req.raw) },
        name,
        spoken.request(name, raw),
      )
      if (!isRefusal(answer) || (answer.refused !== 'no_session' && answer.refused !== 'closed'))
        yield* (yield* doors.whoUses.called(key, name, 'http', spoken.version)).catch(doors.report)
      for (const [header, value] of spoken.headers) c.header(header, value)
      const said = spoken.answer(name, answer)
      return isRefusal(said) && isRefusal(answer) ? refused(c, said, statusOf(answer.refused)) : answered(c, said)
    }),
  )
  return app
}
