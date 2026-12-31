import { Effect } from 'effect'
import { OtherDatabase } from '../store/db/migrate.ts'
import { CannotStart } from './cannot-start.ts'
import { localFolder, startLocalDatabase } from './local-database.ts'
import { startServer, type Started, type StartOptions, type StartTrouble } from './start-server.ts'

export interface LocalOptions extends Pick<
  StartOptions,
  'people' | 'alsoFrom' | 'report' | 'appFolder' | 'plans' | 'pdfPages' | 'rustEngine' | 'workerMemory'
> {
  readonly port?: number
}

const otherState = ({
  message,
  migration,
}: OtherDatabase): string => `${message}. This happens when the code has changed since, also with a local database from earlier the same day.

To keep what is in it, start the state of the code that made it. Git shows when ${migration} changed:
  git log --oneline -- packages/server/migrations/${migration}

If nothing in it matters, begin again with an empty one. This deletes every local file:
  docker compose down --volumes
  rm -r ${localFolder()}files
  bun run start`
export const startLocally = Effect.fn('startLocally')(function* ({
  port = 4100,
  ...options
}: LocalOptions): Effect.fn.Return<Started, StartTrouble> {
  return yield* startServer({
    ...options,
    database: yield* startLocalDatabase(),
    address: `http://localhost:${port}`,
    port,
    host: 'localhost',
    server: `local ${port}`,
    files: `${localFolder()}files`,
  }).pipe(
    Effect.catchTag('CannotStart', (error) =>
      Effect.fail(
        error.cause instanceof OtherDatabase
          ? new CannotStart({ message: otherState(error.cause), cause: error })
          : error,
      ),
    ),
  )
})
