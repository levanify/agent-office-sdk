import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { CannotStart, localFolder, startLocally } from '@office/server'
import { artifactProviders, rustEngineIn, workerMemoryIn } from './settings.ts'
import { peopleHere } from './people.ts'
import { builtApp, report, run, tell, whyNotStarted } from './run.ts'
import { trialIn } from './trial.ts'

const start = Effect.fn('start')(function* () {
  const providers = { ...artifactProviders(process.env), ...workerMemoryIn(process.env), ...rustEngineIn(process.env) }
  const appFolder = yield* builtApp()
  if (appFolder === undefined)
    return yield* new CannotStart({ message: 'The app is not built yet. Run bun --bun run --filter @office/app build, then start again' }
    )
  const trial = process.env['OFFICE_TRIAL_FILE'],
    plans =
      trial === undefined
        ? undefined
        : trialIn(
            yield* readFile(trial, 'utf8').catch((error: unknown) => {
              throw new CannotStart({ message: 'The file that OFFICE_TRIAL_FILE names cannot be read', cause: error })
            }),
            tell,
          )
  const port = Number(process.env['PORT'] ?? 4100)
  run(
    yield* startLocally({
      ...providers,
      port,
      people: yield* peopleHere(process.env, { address: `http://localhost:${port}`, files: `${localFolder()}files` }),
      appFolder,
      report,
      ...(plans === undefined ? {} : { plans }),
    }),
  )
})
yield *
  start().catch((error: unknown) => {
    report(whyNotStarted(error))
    process.exitCode = 1
  })
