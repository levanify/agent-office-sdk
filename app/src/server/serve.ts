import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { startServer } from '@office/server/effect'
import { environment } from './environment.ts'
import { peopleHere } from './people.ts'
import { builtApp, command, ifThere, notStarted, report, run, tell } from './run.ts'
import { readSettings, textOf } from './settings.ts'

const licenceKey = ifThere(() => readFile(new URL('./licence-key.pem', import.meta.url), 'utf8'))
const serve = Effect.gen(function* () {
  const here = yield* environment,
    settings = yield* readSettings(here, textOf, yield* licenceKey),
    appFolder = yield* builtApp
  run(
    yield* startServer({
      ...settings,
      people: yield* peopleHere(here, settings),
      ...(appFolder === undefined ? {} : { appFolder }),
      report,
      tell,
    }),
  )
})
command(serve, notStarted)
