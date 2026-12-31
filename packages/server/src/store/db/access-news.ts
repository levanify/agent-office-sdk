import { Effect } from 'effect'
import { freshId } from './fresh.ts'
import { postgres } from './open-pool.ts'
import { asked } from './postgres.ts'
import { DatabaseError } from './trouble.ts'

interface Heard {
  readonly changed: (organisation: string) => void
  readonly fileSaved: (file: string) => void
  readonly hearsAgain: () => void
  readonly report: (error: unknown) => void
}
interface Probe {
  readonly id: string
  readonly sent: number
}
interface Feed {
  readonly pool: Bun.SQL
  readonly channel: string
}
const patience = 2_500,
  untilGivenUp = 10_000

export class AccessNews {
  readonly #address: string
  readonly #heard: Heard
  #feed: Feed | undefined
  #knownAt: number | undefined
  #pending: Probe | undefined
  #lost = false
  #isClosed = false
  constructor(address: string, heard: Heard) {
    this.#heard = heard
    this.#address = address
  }
  isDeaf(): boolean {
    return this.#lost || this.#knownAt === undefined || performance.now() - this.#knownAt > patience
  }
  readonly listen: Effect.Effect<void, DatabaseError> = Effect.gen({ self: this }, function* () {
    if (this.#isClosed) return
    if (this.#lost || (this.#pending !== undefined && performance.now() - this.#pending.sent >= untilGivenUp)) {
      yield* this.#stop
      return yield* new DatabaseError({
        message: 'The database notification connection was interrupted',
        code: '',
      })
    }
    if (this.#pending !== undefined) return
    const probe = { id: freshId('pulse'), sent: performance.now() }
    const feed = this.#feed ?? this.#start()
    this.#pending = probe
    yield* Effect.gen({ self: this }, function* () {
      if (this.#knownAt === undefined) yield* this.#subscribe(feed)
      if (this.#feed === feed) yield* asked(() => feed.pool.notify(feed.channel, probe.id))
    }).pipe(
      Effect.catchTag('DatabaseError', (error) => {
        if (this.#cancelled(feed, error)) return Effect.void
        return Effect.andThen(this.#feed === feed ? this.#stop : Effect.void, Effect.fail(error))
      }),
    )
  })
  #cancelled(feed: Feed, { code }: DatabaseError): boolean {
    return this.#isClosed && this.#feed !== feed && code === 'ERR_POSTGRES_CONNECTION_CLOSED'
  }
  #start(): Feed {
    const pool = postgres(this.#address, 'news', 1, (error) => {
      if (this.#feed?.pool === pool) {
        this.#lost = true
        this.#heard.report(error)
      }
    })
    return (this.#feed = { pool, channel: freshId('office_news') })
  }
  #subscribe(feed: Feed): Effect.Effect<void, DatabaseError> {
    const { report } = this.#heard
    const listen = (channel: string, receive: (message: string) => void): Effect.Effect<void, DatabaseError> =>
      Effect.suspend(() => {
        let listening = false
        const heard = (message: string): void => {
          if (this.#feed !== feed || this.#lost) return
          try {
            receive(message)
          } catch (error) {
            this.#lost = true
            report(error)
          }
        }
        const connected = (): void => {
          if (listening && this.#feed === feed) this.#lost = true
          listening = true
        }
        return Effect.asVoid(asked(() => feed.pool.listen(channel, heard, connected)))
      })
    return Effect.all(
      [
        listen('office_access', this.#heard.changed),
        listen('office_files', this.#heard.fileSaved),
        listen(feed.channel, (message) => {
          if (this.#pending?.id !== message) return
          if (this.isDeaf()) this.#heard.hearsAgain()
          this.#knownAt = this.#pending.sent
          this.#pending = undefined
        }),
      ],
      { concurrency: 'unbounded', discard: true },
    )
  }
  readonly #stop: Effect.Effect<void, DatabaseError> = Effect.suspend(() => {
    const feed = this.#feed
    this.#feed = undefined
    this.#knownAt = undefined
    this.#pending = undefined
    this.#lost = false
    return feed === undefined ? Effect.void : asked(() => feed.pool.close({ timeout: 0 }))
  })
  readonly close: Effect.Effect<void, DatabaseError> = Effect.suspend(() => {
    this.#isClosed = true
    return this.#stop
  })
}
