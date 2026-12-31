import { type Page, type Ask, nothingHere, everyMethod, get, post } from './route.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import { taking, isRefusal, refuse } from '@office/core'
import { Effect, Schema } from 'effect'
import { unlessShut } from '../access/why-shut.ts'
import { answered, bodyAs, refused } from './answers.ts'
import { addressOf, placeKept, keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

const Chosen = taking({ id: Schema.String.check(Schema.isMaxLength(300)) })
export function accessRoutes(doors: Doors): readonly Page[] {
  const { people, visitors } = doors
  const handled = (ask: Ask): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      if (ask.request.method === 'POST' && !doors.pace.isWithin('signInsFromOneAddress', addressOf(ask, doors)))
        return refused(refuse('too_many', 'Too many tries. Wait a minute'))
      const answer = yield* people.handle(ask.request)
      if (ask.request.method === 'POST') doors.recheck()
      return answer === null ? nothingHere() : new Response(answer.body, answer)
    })
  return [
    { method: everyMethod, path: '/access/*', answer: handled },
    get('/.well-known/*', handled),
    get('/v1/places', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors),
          file = ask.query['file']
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
        return answered(found)
      }),
    ),
    post('/v1/places', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors),
          chosen = yield* bodyAs(ask, Chosen)
        if (isRefusal(key) || isRefusal(chosen))
          return refused(isRefusal(key) ? key : isRefusal(chosen) ? chosen : refuse('invalid', ''))
        const places = yield* unlessShut(() => visitors.places(key))
        if (isRefusal(places)) return refused(places)
        if (!places.some(({ id }) => id === chosen.id))
          return refused(refuse('not_found', 'You do not belong to this organisation'))
        return answered(true, { 'set-cookie': placeKept(doors, chosen.id) })
      }),
    ),
    get('/v1/connecting', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors)
        return answered(
          isRefusal(key)
            ? key
            : yield* unlessShut(() =>
                Effect.gen(function* () {
                  return yield* people.connecting(yield* visitors.person(key))
                }),
              ),
        )
      }),
    ),
  ]
}
