import type { Pool, PoolClient } from 'pg'
import { openPool } from './open-pool.ts'

interface Heard { readonly changed: (organisation: string) => void; readonly fileSaved: (file: string) => void; readonly hearsAgain: () => void; readonly report: (error: unknown) => void }
type Hearing = { readonly state: 'deaf' } | { readonly state: 'hearing'; readonly client: PoolClient; readonly knownAt: number }
const patience = 2_500, untilGivenUp = 10_000

export class AccessNews {
  readonly #pool: Pool
  readonly #heard: Heard
  #hearing: Hearing = { state: 'deaf' }
  #work: Promise<void> | undefined
  #isClosed = false
  constructor(address: string, heard: Heard) {
    this.#heard = heard
    this.#pool = openPool({ connectionString: address, max: 1, connectionTimeoutMillis: 5_000, query_timeout: untilGivenUp }, (error, client) => { this.#lost(client); if (this.#work === undefined) heard.report(error) })
  }
  isDeaf(): boolean { return this.#hearing.state !== 'hearing' || performance.now() - this.#hearing.knownAt > patience }
  listen(): Promise<void> {
    if (this.#isClosed || this.#work !== undefined) return Promise.resolve()
    return this.#work = (this.#hearing.state === 'hearing' ? this.#ask(this.#hearing.client) : this.#connect()).finally(() => { this.#work = undefined })
  }
  async #ask(client: PoolClient): Promise<void> {
    const knownAt = performance.now()
    try {
      await client.query('select 1')
      if (this.#isWith(client)) this.#hearing = { state: 'hearing', client, knownAt }
    } catch (error) {
      this.#lost(client)
      throw error
    }
  }
  async close(): Promise<void> {
    this.#isClosed = true
    await this.#work?.catch(this.#heard.report)
    if (this.#hearing.state === 'hearing') this.#lost(this.#hearing.client)
    await this.#pool.end()
  }
  async #connect(): Promise<void> {
    let client: PoolClient | undefined
    try {
      client = await this.#pool.connect()
      const its = client, knownAt = performance.now()
      its.on('notification', ({ channel, payload }) => { if (payload !== undefined) (channel === 'office_files' ? this.#heard.fileSaved : this.#heard.changed)(payload) })
      await its.query('listen office_access; listen office_files')
      this.#hearing = { state: 'hearing', client: its, knownAt }
    } catch (error) {
      client?.release(true)
      throw error
    }
    this.#heard.hearsAgain()
  }
  #isWith(client: PoolClient): boolean { return this.#hearing.state === 'hearing' && this.#hearing.client === client }
  #lost(client: PoolClient): void {
    if (!this.#isWith(client)) return
    this.#hearing = { state: 'deaf' }
    client.release(true)
  }
}
