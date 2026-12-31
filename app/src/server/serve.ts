import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { startServer } from '@office/server'
import { builtApp, isMissing, report, run, tell, whyNotStarted } from './run.ts'
import { peopleHere } from './people.ts'
import { readSettings } from './settings.ts'

const textOf = (path: string | URL): Effect.Effect<string> => readFile(path, 'utf8')
const licenceKey = (): Effect.Effect<string | undefined> =>
  textOf(new URL('./licence-key.pem', import.meta.url)).catch((error: unknown) => {
    if (isMissing(error)) return undefined
    throw error
  })

const serve = Effect.fn('serve')(function* () {
  const settings = yield* readSettings(process.env, textOf, yield* licenceKey()),
    appFolder = yield* builtApp()
  run(
    yield* startServer({
      ...settings,
      people: yield* peopleHere(process.env, settings),
      ...(appFolder === undefined ? {} : { appFolder }),
      report,
      tell,
    }),
  )
})
yield *
  serve().catch((error: unknown) => {
    report(whyNotStarted(error))
    process.exitCode = 1
  })
