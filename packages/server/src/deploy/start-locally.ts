import type { Served } from '../artifacts/open-file.ts'
import { migrate } from '../store/db/migrate.ts'
import { appPages } from './app-pages.ts'
import { createServer, type Office, type ServerOptions } from './create-server.ts'
import { joinedTypes } from './joined-types.ts'
import { localFolder, startLocalDatabase } from './local-database.ts'
import { WorkerPool } from './worker-pool.ts'

export interface LocalOptions extends Pick<ServerOptions, 'signInWith' | 'alsoFrom' | 'report'> {
  readonly types?: readonly Served[]
  readonly port?: number
  readonly appFolder?: string
}
export interface Started { readonly office: Office; readonly address: string; readonly firstLink: string | undefined }

export const fileWorkers = (fontFolder: URL, report: (error: unknown) => void, limits: { readonly workers?: number; readonly seconds?: number; readonly megabytes?: number } = {}): WorkerPool =>
  new WorkerPool({ ...limits, entry: new URL('./file-worker.ts', import.meta.url), gives: { fontFolder: fontFolder.href }, report })

export async function startLocally({ types, port = 4100, appFolder, ...options }: LocalOptions): Promise<Started> {
  const database = await startLocalDatabase(), address = `http://localhost:${port}`, fontFolder = new URL('../../../draw/fonts/', import.meta.url), joined = await joinedTypes(fontFolder)
  const unknown = types?.find((t) => !joined.some((j) => j.name === t.name))
  if (unknown !== undefined) throw new Error(`The workers do not know the type ${unknown.name}. Add it to joinedTypes in packages/server/src/deploy/joined-types.ts`)
  await migrate(database.owner, database.password)
  const office = createServer({
    ...options, database, types: types ?? joined, origin: address, server: `local ${port}`, files: `${localFolder()}files`, workshop: fileWorkers(fontFolder, options.report),
    ...(appFolder === undefined ? {} : { morePages: appPages(appFolder) }),
  })
  await office.listen({ port, host: 'localhost' })
  const key = await office.signIn.firstKey()
  return { office, address, firstLink: key === undefined ? undefined : `${address}/#key=${key}` }
}
