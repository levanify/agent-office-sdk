import { Effect } from 'effect'
import { CannotStart, localFolder, startLocally } from '@office/server/effect'
import { environment } from './environment.ts'
import { peopleHere } from './people.ts'
import { builtApp, command, notStarted, report, run, tell } from './run.ts'
import { artifactProviders, filledIn, rustEngineIn, textOf, workerMemoryIn } from './settings.ts'
import { trialIn } from './trial.ts'

const start = Effect.gen(function* () {
  const here = yield* environment,
    providers = {
      ...(yield* artifactProviders(here)),
      ...(yield* workerMemoryIn(here)),
      ...rustEngineIn(here),
    },
    appFolder = yield* builtApp
  if (appFolder === undefined)
    return yield* new CannotStart({
      message: 'The app is not built yet. Run bun --bun run --filter @office/app build, then start again',
    })
  const trial = here['OFFICE_TRIAL_FILE'],
    plans =
      trial === undefined
        ? undefined
        : yield* trialIn(
            yield* Effect.mapError(
              textOf(trial),
              (cause) => new CannotStart({ message: 'The file that OFFICE_TRIAL_FILE names cannot be read', cause }),
            ),
            tell,
          )
  const port = Number(filledIn(here, 'PORT') ?? 4100)
  run(
    yield* startLocally({
      ...providers,
      port,
      people: yield* peopleHere(here, { address: `http://localhost:${port}`, files: `${localFolder()}files` }),
      appFolder,
      report,
      ...(plans === undefined ? {} : { plans }),
    }),
  )
})
command(start, notStarted)
