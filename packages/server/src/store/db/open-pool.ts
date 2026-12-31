import { addAbortListener } from 'node:events'
import { Effect } from 'effect'
import { asked } from './postgres.ts'
import { DatabaseError } from './trouble.ts'

export function postgres(
  address: string,
  task: 'maintenance' | 'verification' | 'app' | 'door' | 'work' | 'news',
  max: number,
  report?: (error: Error) => void,
): Bun.SQL {
  return new Bun.SQL(address, {
    adapter: 'postgres',
    max,
    prepare: task !== 'app' && task !== 'work' && task !== 'door',
    idleTimeout: 10,
    connectionTimeout: task === 'news' ? 5 : 15,
    connection: { application_name: 'office-' + task },
    onclose(error) {
      if (error !== null && !('code' in error && error.code === 'ERR_POSTGRES_IDLE_TIMEOUT')) report?.(error)
    },
  })
}

interface Waiting {
  readonly accept: (pool: Bun.SQL) => void
  readonly reject: () => void
}
interface Held {
  readonly client: Bun.ReservedSQL
  readonly release: (broken: boolean) => Effect.Effect<void, DatabaseError>
}
const closed = (): DatabaseError => new DatabaseError({ message: 'Database closed', code: '' }),
  tooLong = (): DatabaseError => new DatabaseError({ message: 'Database admission timed out', code: '' })
const reservedIn = async (pool: Bun.SQL, signal: AbortSignal): Promise<Bun.ReservedSQL> => {
  const client = await pool.reserve({ signal })
  if (signal.aborted) client.release()
  return client
}

export class Sessions {
  readonly #open: () => Bun.SQL
  readonly #max: number
  readonly #pools = new Set<Bun.SQL>()
  readonly #idle: Bun.SQL[] = []
  readonly #waiting = new Set<Waiting>()
  #closed = false
  constructor(address: string, task: 'app' | 'door' | 'work', max: number, report: (error: Error) => void) {
    this.#open = () => postgres(address, task, 1, report)
    this.#max = max
  }
  readonly reserve: Effect.Effect<Held, DatabaseError> = Effect.uninterruptibleMask((restore) =>
    Effect.gen({ self: this }, function* () {
      const tooLate = AbortSignal.timeout(15_000),
        pool = yield* restore(this.#take(tooLate))
      const client = yield* restore(asked((left) => reservedIn(pool, AbortSignal.any([left, tooLate])))).pipe(
        Effect.onError(() => this.#give(pool)),
      )
      return {
        client,
        release: (broken: boolean) =>
          asked(async () => (broken ? client.close() : client.release())).pipe(Effect.ensuring(this.#give(pool))),
      }
    }),
  )

  #take(tooLate: AbortSignal): Effect.Effect<Bun.SQL, DatabaseError> {
    return Effect.suspend(() => {
      if (this.#closed) return Effect.fail(closed())
      const idle = this.#idle.pop()
      if (idle !== undefined) return Effect.succeed(idle)
      if (this.#pools.size < this.#max) {
        const pool = this.#open()
        this.#pools.add(pool)
        return Effect.succeed(pool)
      }
      return this.#wait(tooLate)
    })
  }
  #wait(tooLate: AbortSignal): Effect.Effect<Bun.SQL, DatabaseError> {
    return Effect.callback((resume) => {
      let given: Bun.SQL | undefined
      const refuse = (why: DatabaseError): void => {
        this.#waiting.delete(waiting)
        timeout[Symbol.dispose]()
        resume(Effect.fail(why))
      }
      const waiting: Waiting = {
        accept: (pool) => {
          given = pool
          timeout[Symbol.dispose]()
          resume(Effect.succeed(pool))
        },
        reject: () => {
          refuse(closed())
        },
      }
      const timeout = addAbortListener(tooLate, () => {
        refuse(tooLong())
      })
      this.#waiting.add(waiting)
      return Effect.suspend(() => {
        this.#waiting.delete(waiting)
        timeout[Symbol.dispose]()
        return given === undefined ? Effect.void : this.#give(given)
      })
    })
  }
  #give(pool: Bun.SQL): Effect.Effect<void> {
    return Effect.sync(() => {
      if (this.#closed) return
      for (const next of this.#waiting) {
        this.#waiting.delete(next)
        next.accept(pool)
        return
      }
      this.#idle.push(pool)
    })
  }
  readonly close: Effect.Effect<void, DatabaseError> = Effect.suspend(() => {
    this.#closed = true
    for (const waiting of this.#waiting) waiting.reject()
    this.#waiting.clear()
    this.#idle.length = 0
    return Effect.forEach(this.#pools, (pool) => asked(() => pool.close()), {
      concurrency: 'unbounded',
      discard: true,
    })
  })
}
