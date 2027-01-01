import { Effect } from 'effect'
import { Client, Pool, type ClientConfig, type PoolClient } from 'pg'
import { asked, databaseError } from './postgres.ts'
import { DatabaseError } from './trouble.ts'

type Task = 'maintenance' | 'verification' | 'app' | 'door' | 'work' | 'news'
const settingsOf = (address: string, task: Task): ClientConfig => ({
  connectionString: address,
  connectionTimeoutMillis: task === 'news' ? 5_000 : 15_000,
  application_name: 'office-' + task,
})
export const oneClient = (address: string, task: Task): Client => new Client(settingsOf(address, task))
export function openPool(address: string, task: Task, max: number, report: (error: Error) => void): Pool {
  const pool = new Pool({ ...settingsOf(address, task), max, idleTimeoutMillis: 10_000 })
  pool.on('connect', (client) => {
    client.on('error', report)
  })
  pool.on('error', () => undefined)
  return pool
}

interface Held {
  readonly client: PoolClient
  readonly release: (broken: boolean) => Effect.Effect<void>
}
const closed = (): DatabaseError => new DatabaseError({ message: 'Database closed', code: '' })

export class Sessions {
  readonly #pool: Pool
  readonly #waiting = new Set<() => void>()
  #closed = false
  constructor(address: string, task: 'app' | 'door' | 'work', max: number, report: (error: Error) => void) {
    this.#pool = openPool(address, task, max, report)
  }
  readonly reserve: Effect.Effect<Held, DatabaseError> = Effect.suspend(() =>
    this.#closed ? Effect.fail(closed()) : this.#wait,
  )
  readonly #wait: Effect.Effect<Held, DatabaseError> = Effect.callback((resume) => {
    let given: PoolClient | undefined,
      isOver = false
    const refuse = (): void => {
      isOver = true
      this.#waiting.delete(refuse)
      resume(Effect.fail(closed()))
    }
    this.#waiting.add(refuse)
    this.#pool.connect((error, client) => {
      this.#waiting.delete(refuse)
      if (client === undefined) resume(Effect.fail(databaseError(error)))
      else if (isOver) client.release()
      else {
        given = client
        resume(
          Effect.succeed({
            client,
            release: (broken) =>
              Effect.sync(() => {
                client.release(broken)
              }),
          }),
        )
      }
    })
    return Effect.sync(() => {
      isOver = true
      this.#waiting.delete(refuse)
      given?.release()
    })
  })
  readonly close: Effect.Effect<void, DatabaseError> = Effect.suspend(() => {
    this.#closed = true
    for (const refuse of this.#waiting) refuse()
    return asked(() => this.#pool.end())
  })
}
