import { OtherDatabase } from '../store/db/migrate.ts'
import { CannotStart } from './cannot-start.ts'
import { localFolder, startLocalDatabase } from './local-database.ts'
import { startServer, type StartOptions, type Started } from './start-server.ts'

export interface LocalOptions extends Pick<
  StartOptions,
  'signInWith' | 'alsoFrom' | 'report' | 'appFolder' | 'plans' | 'boardFrames' | 'contactTables' | 'pdfPages'
> {
  readonly port?: number
}

const otherState = ({
  message,
  migration,
}: OtherDatabase): string => `${message}. This happens when the code has changed since, also with a local database from earlier the same day.

To keep what is in it, start the state of the code that made it. Git shows when ${migration} changed:
  git log --oneline -- packages/server/migrations/${migration}

If nothing in it matters, begin again with an empty one. This deletes every local account and file:
  docker compose down --volumes
  rm -r ${localFolder()}files
  bun run start`
export const startLocally = async ({ port = 4100, ...options }: LocalOptions): Promise<Started> =>
  startServer({
    ...options,
    database: await startLocalDatabase(),
    address: `http://localhost:${port}`,
    port,
    host: 'localhost',
    server: `local ${port}`,
    files: `${localFolder()}files`,
  }).catch((error: unknown) => {
    throw error instanceof CannotStart && error.cause instanceof OtherDatabase
      ? new CannotStart(otherState(error.cause), { cause: error })
      : error
  })
