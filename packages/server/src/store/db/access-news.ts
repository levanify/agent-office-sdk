import { Effect } from 'effect'
import { freshId } from './fresh.ts'
import type { Client } from 'pg'
import { oneClient } from './open-pool.ts'
import { asked, queries } from './postgres.ts'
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
  readonly client: Client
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
    const isNew = this.#feed === undefined,
      feed = this.#feed ?? this.#start()
    this.#pending = probe
    yield* Effect.gen({ self: this }, function* () {
      if (isNew) yield* asked(() => feed.client.connect())
      if (this.#feed !== feed) return
      yield* queries(feed.client).query(
        `listen office_access; listen office_files; listen "${feed.channel}"; notify "${feed.channel}", '${probe.id}'`,
      )
    }).pipe(
      Effect.catchTag('DatabaseError', (error) => {
        if (this.#isClosed && this.#feed !== feed) return Effect.void
        return Effect.andThen(this.#feed === feed ? this.#stop : Effect.void, Effect.fail(error))
      }),
    )
  })
  #start(): Feed {
    const { report } = this.#heard,
      client = oneClient(this.#address, 'news'),
      feed = { client, channel: freshId('office_news') }
    const lost = (error: Error): void => {
      if (this.#feed !== feed || this.#lost) return
      this.#lost = true
      report(error)
    }
    client.on('error', lost)
    client.on('end', () => {
      lost(new DatabaseError({ message: 'The database ended the connection that brings news', code: '' }))
    })
    client.on('notification', ({ channel, payload = '' }) => {
      if (this.#feed !== feed || this.#lost) return
      try {
        this.#hears(feed, channel, payload)
      } catch (error) {
        this.#lost = true
        report(error)
      }
    })
    return (this.#feed = feed)
  }
  #hears(feed: Feed, channel: string, message: string): void {
    if (channel === 'office_access') this.#heard.changed(message)
    else if (channel === 'office_files') this.#heard.fileSaved(message)
    else if (channel === feed.channel && this.#pending?.id === message) {
      if (this.isDeaf()) this.#heard.hearsAgain()
      this.#knownAt = this.#pending.sent
      this.#pending = undefined
    }
  }
  readonly #stop: Effect.Effect<void, DatabaseError> = Effect.suspend(() => {
    const feed = this.#feed
    this.#feed = undefined
    this.#knownAt = undefined
    this.#pending = undefined
    this.#lost = false
    return feed === undefined ? Effect.void : asked(() => feed.client.end())
  })
  readonly close: Effect.Effect<void, DatabaseError> = Effect.suspend(() => {
    this.#isClosed = true
    return this.#stop
  })
}
