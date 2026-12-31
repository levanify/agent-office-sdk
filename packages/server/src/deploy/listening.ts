import { Effect } from 'effect'
import type { Hono } from 'hono'
import { limits } from '../access/limits.data.ts'
import { nowEvery, type Connection } from '../live/connection.ts'
import type { Rooms } from '../live/rooms.ts'
import { after, every } from './lifetime.ts'

const mostUnanswered = 3
interface Open {
  readonly connection: Connection
  readonly unanswered: number
  readonly at: number
}
type Line = Bun.ServerWebSocket<string>
export interface Listening {
  readonly port: number
  readonly close: () => Effect.Effect<void>
}
export interface Where {
  readonly port: number
  readonly host?: string
  readonly addressHeader?: string | undefined
}

function headerBytes(request: Request): number {
  let bytes = Buffer.byteLength(request.url)
  for (const [name, value] of request.headers) bytes += Buffer.byteLength(name) + Buffer.byteLength(value) + 4
  return bytes
}

const handle = Effect.fn('handle')(function* (
  app: Hono,
  request: Request,
  server: Bun.Server<string>,
  peerAddress: string,
) {
  const bindings = { peerAddress, pendingRequests: server.pendingRequests, pendingWebSockets: server.pendingWebSockets }
  if (request.body === null) {
    server.timeout(request, limits.seconds.betweenRequests)
    return app.fetch(request, bindings)
  }
  server.timeout(request, 0)
  const deadline = new AbortController()
  const stop = after(limits.seconds.forOneRequest * 1_000, () => {
    deadline.abort()
  })
  try {
    const body = request.body.pipeThrough(new TransformStream<Uint8Array, Uint8Array>(), { signal: deadline.signal })
    return yield* Effect.promise(() => app.fetch(new Request(request, { method: request.method, body }), bindings))
  } finally {
    stop()
    server.timeout(request, limits.seconds.betweenRequests)
  }
})

export function listenOn(
  app: Hono,
  rooms: Rooms,
  isKnown: (origin: string) => boolean,
  { port, host = '127.0.0.1', addressHeader }: Where,
): Listening {
  const open = new Map<Line, Open>()
  const server = Bun.serve<string>({
    hostname: host,
    port,
    development: false,
    reusePort: false,
    idleTimeout: limits.seconds.forTheHeaders,
    maxRequestBodySize: limits.bytes.upload,
    fetch(request, current) {
      if (headerBytes(request) > 32 * 1024) return new Response(null, { status: 431 })
      const peer = current.requestIP(request)?.address ?? ''
      if (!request.headers.has('upgrade')) return handle(app, request, current, peer)
      const origin = request.headers.get('origin')
      const forwarded =
        addressHeader === undefined ? undefined : request.headers.get(addressHeader)?.split(',').at(-1)?.trim()
      const from = forwarded === undefined || forwarded === '' ? peer : forwarded
      if (
        request.method !== 'GET' ||
        request.headers.get('upgrade')?.toLowerCase() !== 'websocket' ||
        new URL(request.url).pathname !== '/live' ||
        (origin !== null && !isKnown(origin)) ||
        open.size >= limits.atOnce.lines ||
        rooms.silentFrom(from) >= limits.atOnce.silentLinesFromOneAddress
      )
        return new Response(null, { status: 403 })
      if (!current.upgrade(request, { data: from })) return new Response(null, { status: 400 })
      return undefined
    },
    error(error) {
      rooms.world.report(error)
      return new Response(null, { status: 500 })
    },
    websocket: {
      maxPayloadLength: limits.bytes.message,
      idleTimeout: 0,
      sendPings: false,
      open(line) {
        const connection = rooms.connect(
          {
            send: (text) => {
              if (line.readyState === 1) line.sendText(text)
            },
            close: () => {
              line.close()
            },
          },
          line.data,
        )
        open.set(line, { connection, unanswered: 0, at: rooms.now })
      },
      pong(line) {
        const state = open.get(line)
        if (state !== undefined) open.set(line, { connection: state.connection, unanswered: 0, at: rooms.now })
      },
      message(line, message) {
        const state = open.get(line)
        if (typeof message === 'string') state?.connection.said(message)
        else state?.connection.end()
      },
      close(line) {
        const state = open.get(line)
        open.delete(line)
        state?.connection.end()
      },
    },
  })
  const stop = every(nowEvery, () => {
    for (const [line, { connection, unanswered, at }] of open) {
      if (unanswered >= mostUnanswered) {
        connection.end(at)
        line.terminate()
      } else {
        open.set(line, { connection, unanswered: unanswered + 1, at })
        line.ping()
      }
    }
  })
  return {
    port: server.port ?? port,
    close: () =>
      Effect.gen(function* () {
        stop()
        for (const line of open.keys()) line.terminate()
        yield* Effect.promise(() => server.stop(true))
      }),
  }
}
