import type { Trouble } from '../artifacts/trouble.ts'
import { taking, isRefusal, refuse } from '@office/core'
import { Hono, type Context } from 'hono'
import { Effect, Schema } from 'effect'
import { unlessShut } from '../access/why-shut.ts'
import { answered, bodyAs, refused } from './answers.ts'
import { addressOf, keepPlace, keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

const Chosen = taking({ id: Schema.String.check(Schema.isMaxLength(300)) })
export function accessRoutes(doors: Doors): Hono {
  const app = new Hono(),
    { people, visitors } = doors
  const handled = (c: Context): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      if (c.req.method === 'POST' && !doors.pace.isWithin('signInsFromOneAddress', addressOf(c, doors)))
        return refused(c, refuse('too_many', 'Too many tries. Wait a minute'))
      const answer = yield* Effect.promise(() => people.handle(c.req.raw))
      if (c.req.method === 'POST') doors.recheck()
      return answer === null ? c.notFound() : new Response(answer.body, answer)
    })
  app.all('/access/*', handled)
  app.get('/.well-known/*', handled)
  app.get('/v1/places', (c) =>
    Effect.gen(function* () {
      const key = keyOf(c, doors),
        file = c.req.query('file')
      const found = isRefusal(key)
        ? key
        : yield* unlessShut(() =>
            Effect.gen(function* () {
              return {
                places: yield* visitors.places(key),
                ...(file === undefined ? {} : { holds: yield* visitors.placeOf(key, file) }),
              }
            }),
          )
      return answered(c, found)
    }),
  )
  app.post('/v1/places', (c) =>
    Effect.gen(function* () {
      const key = keyOf(c, doors),
        chosen = yield* bodyAs(c, Chosen)
      if (isRefusal(key) || isRefusal(chosen))
        return refused(c, isRefusal(key) ? key : isRefusal(chosen) ? chosen : refuse('invalid', ''))
      const places = yield* unlessShut(() => visitors.places(key))
      if (isRefusal(places)) return refused(c, places)
      if (!places.some(({ id }) => id === chosen.id))
        return refused(c, refuse('not_found', 'You do not belong to this organisation'))
      keepPlace(c, doors, chosen.id)
      return answered(c, true)
    }),
  )
  app.get('/v1/connecting', (c) =>
    Effect.gen(function* () {
      const key = keyOf(c, doors)
      return answered(
        c,
        isRefusal(key)
          ? key
          : yield* unlessShut(() =>
              Effect.gen(function* () {
                return yield* Effect.promise(() => people.connecting(yield * visitors.person(key)))
              }),
            ),
      )
    }),
  )
  return app
}
