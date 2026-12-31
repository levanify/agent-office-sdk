import { type Page, get, post, nothingHere } from './route.ts'
import { reporting } from '../store/db/trouble.ts'
import { Effect } from 'effect'
import { traceOf } from '@agent-access/client'
import { connectionHeader, contractVersion, isRefusal, versionHeader } from '@office/core'
import { actionCalled } from '../actions/handlers.ts'
import { unlessShut } from '../access/why-shut.ts'
import { perform } from '../actions/perform.ts'
import { answered, jsonOf, refused, statusOf, json } from './answers.ts'
import { keyOf } from './caller.ts'
import { describeAll } from './description.ts'
import type { Doors } from './doors.ts'

export function actionRoutes(doors: Doors): readonly Page[] {
  return [
    get('/v1/description', () =>
      Effect.sync(() =>
        json(describeAll(doors.contract, doors.version, doors.types, doors.versions.all), 200, {
          'cache-control': 'public, max-age=300',
        }),
      ),
    ),
    post('/v1/:action', (ask) =>
      Effect.gen(function* () {
        const name = actionCalled(ask.params['action'] ?? ''),
          key = keyOf(ask, doors)
        if (name === undefined) return nothingHere()
        if (isRefusal(key)) return refused(key)
        const raw = yield* jsonOf(ask),
          spoken = isRefusal(raw)
            ? raw
            : yield* unlessShut(() =>
                Effect.gen(function* () {
                  return doors.versions.spoken(yield* doors.whoUses.versionOf(key, ask.header(versionHeader)))
                }),
              )
        if (isRefusal(spoken)) return refused(spoken, undefined, { [versionHeader]: contractVersion })
        const answer = yield* perform(
          doors.desk,
          { key, connection: ask.header(connectionHeader), trace: traceOf(ask.request) },
          name,
          spoken.request(name, raw),
        )
        if (!isRefusal(answer) || (answer.refused !== 'no_session' && answer.refused !== 'closed'))
          yield* reporting(doors.report)(doors.whoUses.called(key, name, 'http', spoken.version))
        const headers = Object.fromEntries(spoken.headers),
          said = spoken.answer(name, answer)
        return isRefusal(said)
          ? refused(said, statusOf((isRefusal(answer) ? answer : said).refused), headers)
          : answered(said, headers)
      }),
    ),
  ]
}
