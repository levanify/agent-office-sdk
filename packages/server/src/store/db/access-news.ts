import { freshId } from './fresh.ts'
import { postgres } from './open-pool.ts'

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
  async listen(): Promise<void> {
    if (this.#isClosed) return
    if (this.#lost || (this.#pending !== undefined && performance.now() - this.#pending.sent >= untilGivenUp)) {
      await this.#stop()
      throw new Error('The database notification connection was interrupted')
    }
    if (this.#pending !== undefined) return
    const probe = { id: freshId('pulse'), sent: performance.now() }
    const feed = this.#feed ?? this.#start()
    this.#pending = probe
    try {
      if (this.#knownAt === undefined) await this.#subscribe(feed)
      if (this.#feed === feed) await feed.pool.notify(feed.channel, probe.id)
    } catch (error) {
      if (this.#cancelled(feed, error)) return
      if (this.#feed === feed) await this.#stop()
      throw error
    }
  }
  #cancelled(feed: Feed, error: unknown): boolean {
    return (
      this.#isClosed &&
      this.#feed !== feed &&
      error instanceof Error &&
      'code' in error &&
      error.code === 'ERR_POSTGRES_CONNECTION_CLOSED'
    )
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
  async #subscribe(feed: Feed): Promise<void> {
    const { report } = this.#heard
    const listen = async (channel: string, receive: (message: string) => void): Promise<void> => {
      let listening = false
      await feed.pool.listen(
        channel,
        (message) => {
          if (this.#feed !== feed || this.#lost) return
          try {
            receive(message)
          } catch (error) {
            this.#lost = true
            report(error)
          }
        },
        () => {
          if (listening && this.#feed === feed) this.#lost = true
          listening = true
        },
      )
    }
    await Promise.all([
      listen('office_access', this.#heard.changed),
      listen('office_files', this.#heard.fileSaved),
      listen(feed.channel, (message) => {
        if (this.#pending?.id !== message) return
        if (this.isDeaf()) this.#heard.hearsAgain()
        this.#knownAt = this.#pending.sent
        this.#pending = undefined
      }),
    ])
  }
  async #stop(): Promise<void> {
    const feed = this.#feed
    this.#feed = undefined
    this.#knownAt = undefined
    this.#pending = undefined
    this.#lost = false
    await feed?.pool.close({ timeout: 0 })
  }
  close(): Promise<void> {
    this.#isClosed = true
    return this.#stop()
  }
}
