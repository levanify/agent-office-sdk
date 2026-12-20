import { addAbortListener } from 'node:events'

export function postgres(address: string, task: 'maintenance' | 'verification' | 'app' | 'door' | 'work' | 'news', max: number, report?: (error: Error) => void): Bun.SQL {
  return new Bun.SQL(address, {
    adapter: 'postgres', max, prepare: task !== 'app' && task !== 'work' && task !== 'door', idleTimeout: 10, connectionTimeout: task === 'news' ? 5 : 15, connection: { application_name: 'office-' + task },
    onclose(error) { if (error !== null && !('code' in error && error.code === 'ERR_POSTGRES_IDLE_TIMEOUT')) report?.(error) },
  })
}

interface Waiting { readonly accept: (pool: Bun.SQL) => void; readonly reject: (reason: Error) => void }
interface Held { readonly client: Bun.ReservedSQL; readonly release: (broken: boolean) => Promise<void> }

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
  async reserve(): Promise<Held> {
    const signal = AbortSignal.timeout(15_000), pool = await this.#take(signal)
    try {
      const client = await pool.reserve({ signal })
      return { client, release: async (broken) => {
        try { await (broken ? client.close() : client.release()) } finally { this.#give(pool) }
      } }
    } catch (error) {
      this.#give(pool)
      throw error
    }
  }
  async #take(signal: AbortSignal): Promise<Bun.SQL> {
    if (this.#closed) throw new Error('Database closed')
    const idle = this.#idle.pop()
    if (idle !== undefined) return idle
    if (this.#pools.size < this.#max) {
      const pool = this.#open()
      this.#pools.add(pool)
      return pool
    }
    const { promise, resolve, reject } = Promise.withResolvers<Bun.SQL>()
    const waiting = { accept: resolve, reject }
    this.#waiting.add(waiting)
    const timeout = addAbortListener(signal, () => { if (this.#waiting.delete(waiting)) reject(new Error('Database admission timed out')) })
    try { return await promise } finally { timeout[Symbol.dispose](); this.#waiting.delete(waiting) }
  }
  #give(pool: Bun.SQL): void {
    if (this.#closed) return
    for (const next of this.#waiting) {
      this.#waiting.delete(next)
      next.accept(pool)
      return
    }
    this.#idle.push(pool)
  }
  async close(): Promise<void> {
    this.#closed = true
    for (const waiting of this.#waiting) waiting.reject(new Error('Database closed'))
    this.#waiting.clear()
    this.#idle.length = 0
    await Promise.all([...this.#pools].map((pool) => pool.close()))
  }
}
