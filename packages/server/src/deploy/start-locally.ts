import type { Served } from '../artifacts/open-file.ts'
import { picturePainter } from '../pictures/painter.ts'
import { migrate } from '../store/db/migrate.ts'
import { appPages } from './app-pages.ts'
import { createServer, type Office, type ServerOptions } from './create-server.ts'
import { localFolder, startLocalDatabase } from './local-database.ts'

export interface LocalOptions extends Pick<ServerOptions, 'signInWith' | 'alsoFrom' | 'report'> {
  readonly types: readonly Served[]
  readonly port?: number
  readonly appFolder?: string
}
export interface Started { readonly office: Office; readonly address: string; readonly firstLink: string | undefined }

export async function startLocally({ types, port = 4100, appFolder, ...options }: LocalOptions): Promise<Started> {
  const database = await startLocalDatabase(), address = `http://localhost:${port}`
  await migrate(database.owner, database.password)
  const office = createServer({
    ...options, database, types, origin: address, server: `local ${port}`, files: `${localFolder()}files`, painter: await picturePainter(new URL('../../../draw/fonts/', import.meta.url)),
    ...(appFolder === undefined ? {} : { morePages: appPages(appFolder) }),
  })
  await office.listen({ port, host: 'localhost' })
  const key = await office.signIn.firstKey()
  return { office, address, firstLink: key === undefined ? undefined : `${address}/#key=${key}` }
}
