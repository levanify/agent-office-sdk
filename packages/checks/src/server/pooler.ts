import { once } from 'node:events'
import { connect, createServer, type Socket } from 'node:net'

type Link = Socket
export interface Pooler {
  readonly address: (owner: string) => string
  readonly swaps: () => number
  readonly users: () => readonly string[]
  readonly wrong: () => readonly string[]
  readonly stop: () => void
}
const letterOf = (message: Buffer): string => String.fromCharCode(message[0] ?? 0)
const cut = (rest: Buffer, hasLetter: boolean): { readonly message: Buffer; readonly rest: Buffer } | undefined => {
  const from = hasLetter ? 1 : 0
  if (rest.length < from + 4) return undefined
  const end = from + rest.readInt32BE(from)
  return rest.length < end ? undefined : { message: rest.subarray(0, end), rest: rest.subarray(end) }
}
const allowed = ['application_name', 'client_encoding', 'database', 'datestyle', 'timezone', 'user']
const ofOneSession =
  /^\s*(listen|unlisten|prepare|declare .* with hold)\b|\bpg_(try_)?advisory_lock|^\s*set (?!local|transaction)/i
const sslAsked = 80_877_103

class Pool {
  readonly #idle: Link[] = []
  readonly #waiting: Link[] = []
  readonly #holder = new Map<Link, Link>()
  readonly #held = new Map<Link, Link>()
  readonly #last = new Map<Link, Link>()
  readonly #ahead = new Map<Link, readonly Buffer[]>()
  readonly #open = new Map<Link, number>()
  #swaps = 0
  swaps(): number {
    return this.#swaps
  }
  isIn(client: Link): boolean {
    return this.#open.has(client)
  }
  joins(client: Link, server: Link): void {
    this.#held.set(client, server)
    this.#holder.set(server, client)
  }
  says(client: Link, message: Buffer): void {
    if (this.isIn(client)) this.#ahead.set(client, [...(this.#ahead.get(client) ?? []), message])
    else this.#held.get(client)?.write(message)
  }
  flush(client: Link): void {
    const ahead = this.#ahead.get(client) ?? []
    if (ahead.length === 0) return
    const server = this.#held.get(client) ?? this.#another(client)
    if (server === undefined) {
      if (!this.#waiting.includes(client)) this.#waiting.push(client)
      return
    }
    if (!this.#held.has(client) && this.#last.get(server) !== client) this.#swaps++
    this.joins(client, server)
    this.#ahead.delete(client)
    const asks = ahead.filter((message) => 'QS'.includes(letterOf(message))).length
    this.#open.set(client, (this.#open.get(client) ?? 0) + asks)
    server.write(Buffer.concat([...ahead]))
  }
  answers(server: Link, message: Buffer): void {
    const client = this.#holder.get(server)
    client?.write(message)
    if (client === undefined || letterOf(message) !== 'Z') return
    const open = Math.max(0, (this.#open.get(client) ?? 0) - 1)
    this.#open.set(client, open)
    if (open === 0 && message[5] === 'I'.charCodeAt(0)) this.#free(server, client)
  }
  leaves(client: Link): void {
    if (this.#waiting.includes(client)) this.#waiting.splice(this.#waiting.indexOf(client), 1)
    this.#held.get(client)?.end()
  }
  closed(server: Link): void {
    if (this.#idle.includes(server)) this.#idle.splice(this.#idle.indexOf(server), 1)
    this.#holder.get(server)?.end()
  }
  close(): void {
    for (const server of [...this.#idle, ...this.#held.values()]) server.end()
  }
  #another(client: Link): Link | undefined {
    const at = this.#idle.findIndex((server) => this.#last.get(server) !== client)
    return this.#idle.splice(Math.max(at, 0), 1)[0]
  }
  #free(server: Link, client: Link): void {
    this.#last.set(server, client)
    this.#held.delete(client)
    this.#holder.delete(server)
    this.#idle.push(server)
    const next = this.#waiting.shift()
    if (next !== undefined) this.flush(next)
  }
}

export async function pooler(database: string): Promise<Pooler> {
  const { hostname, port } = new URL(database),
    pools = new Map<string, Pool>(),
    poolOf = new Map<Link, Pool>(),
    rests = new Map<Link, Buffer>(),
    users = new Set<string>(),
    wrong = new Set<string>()
  const looks = (message: Buffer): void => {
    const letter = letterOf(message),
      name = message.subarray(5, message.indexOf(0, 5)).toString('utf8'),
      text = letter === 'Q' ? name : message.subarray(6 + name.length).toString('utf8')
    if (letter === 'P' && name !== '') wrong.add(`the prepared statement ${name}`)
    if ((letter === 'P' || letter === 'Q') && ofOneSession.test(text)) wrong.add(text.slice(0, 80))
  }
  const begins = (client: Link, startup: Buffer): void => {
    const words = startup.subarray(8).toString('utf8').split('\0'),
      its = new Map(words.flatMap((word, at) => (at % 2 === 0 && word !== '' ? [[word, words[at + 1] ?? '']] : []))),
      user = its.get('user') ?? '',
      group = `${user} ${its.get('database') ?? ''}`,
      pool = pools.get(group) ?? new Pool()
    for (const name of its.keys()) if (!allowed.includes(name.toLowerCase())) wrong.add(`the setting ${name}`)
    users.add(user)
    pools.set(group, pool)
    poolOf.set(client, pool)
    const server = connect(Number(port === '' ? 5432 : port), hostname)
    server.on('data', (bytes: Buffer) => {
      const all = Buffer.concat([rests.get(server) ?? Buffer.alloc(0), bytes])
      rests.set(server, all)
      for (let next = cut(all, true); next !== undefined; next = cut(next.rest, true)) {
        rests.set(server, next.rest)
        pool.answers(server, next.message)
      }
    })
    server.on('error', () => server.destroy())
    server.on('close', () => {
      rests.delete(server)
      pool.closed(server)
    })
    pool.joins(client, server)
    server.write(startup)
  }
  const clients = new Set<Link>(),
    door = createServer((client) => {
      clients.add(client)
      client.on('data', (bytes: Buffer) => {
        const all = Buffer.concat([rests.get(client) ?? Buffer.alloc(0), bytes])
        rests.set(client, all)
        for (let next = cut(all, poolOf.has(client)); next !== undefined; next = cut(next.rest, poolOf.has(client))) {
          rests.set(client, next.rest)
          const message = Buffer.from(next.message),
            pool = poolOf.get(client)
          if (pool === undefined && message.readInt32BE(4) === sslAsked) client.write('N')
          else if (pool === undefined) begins(client, message)
          else if (letterOf(message) !== 'X') {
            if (pool.isIn(client)) looks(message)
            pool.says(client, message)
          }
        }
        poolOf.get(client)?.flush(client)
      })
      client.on('error', () => client.destroy())
      client.on('close', () => {
        clients.delete(client)
        rests.delete(client)
        poolOf.get(client)?.leaves(client)
      })
    })
  door.listen(0, '127.0.0.1')
  await once(door, 'listening')
  const own = door.address()
  if (own === null || typeof own === 'string') throw new Error('The pooler has no port')
  return {
    address: (owner) => {
      const at = new URL(owner)
      at.hostname = '127.0.0.1'
      at.port = String(own.port)
      return at.href
    },
    swaps: () => [...pools.values()].reduce((all, pool) => all + pool.swaps(), 0),
    users: () => [...users].toSorted(),
    wrong: () => [...wrong],
    stop: () => {
      for (const pool of pools.values()) pool.close()
      for (const client of clients) client.destroy()
      door.close()
    },
  }
}
