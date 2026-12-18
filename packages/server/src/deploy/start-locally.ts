import { localFolder, startLocalDatabase } from './local-database.ts'
import { startServer, type StartOptions, type Started } from './start-server.ts'

export interface LocalOptions extends Pick<StartOptions, 'signInWith' | 'alsoFrom' | 'report' | 'appFolder'> { readonly port?: number }

export const startLocally = async ({ port = 4100, ...options }: LocalOptions): Promise<Started> =>
  startServer({ ...options, database: await startLocalDatabase(), address: `http://localhost:${port}`, port, host: 'localhost', server: `local ${port}`, files: `${localFolder()}files` })
