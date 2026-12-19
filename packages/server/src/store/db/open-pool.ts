import { Pool, type PoolClient } from 'pg'

type Options = ConstructorParameters<typeof Pool>[0]
const heardOnItsConnection = (): void => undefined
export function openPool(options: Options, lost: (error: Error, client: PoolClient) => void): Pool {
  const pool = new Pool(options)
  pool.on('connect', (client) => { client.on('error', (error) => { lost(error, client) }) })
  pool.on('error', heardOnItsConnection)
  return pool
}
