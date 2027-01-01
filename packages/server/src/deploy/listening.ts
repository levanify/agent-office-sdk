import { createServer, type IncomingMessage, type ServerResponse } from 'node:http'
import type { Duplex } from 'node:stream'
import { Effect } from 'effect'
import { WebSocketServer, type WebSocket } from 'ws'
import { limits } from '../access/limits.data.ts'
import { nowEvery, type Connection } from '../live/connection.ts'
import type { HttpDoor } from '../http/http-door.ts'
import type { Rooms } from '../live/rooms.ts'
import { answerOf, aside } from '../store/db/running.ts'
import { asItCame, type DiskRefused } from '../store/db/trouble.ts'
import { every } from './timers.ts'
import { only, requestFrom, sendBack } from './web-requests.ts'

const mostUnanswered = 3
interface Open {
  readonly connection: Connection
  readonly unanswered: number
  readonly at: number
}
export interface Listening {
  readonly port: number
  readonly pendingRequests: number
  readonly pendingWebSockets: number
  readonly close: Effect.Effect<void>
}
export interface Where {
  readonly port: number
  readonly host?: string
  readonly addressHeader?: string | undefined
}

const refusedLine = 'HTTP/1.1 403 Forbidden\r\nconnection: close\r\ncontent-length: 0\r\n\r\n'
const refuse = (socket: Duplex): void => {
  socket.on('error', () => socket.destroy())
  socket.end(refusedLine, () => socket.destroy())
}
const lastOf = (said: string | readonly string[] | undefined): string =>
  (typeof said === 'string' ? said : (said?.join() ?? '')).split(',').at(-1)?.trim() ?? ''
const tooLarge = ({ headers }: IncomingMessage): boolean => Number(headers['content-length'] ?? 0) > limits.bytes.upload

export const listenOn = (
  { fetch: answer }: HttpDoor,
  rooms: Rooms,
  isKnown: (origin: string) => boolean,
  { port, host = '127.0.0.1', addressHeader }: Where,
): Effect.Effect<Listening> =>
  Effect.gen(function* () {
    const open = new Map<WebSocket, Open>(),
      { report } = rooms.world
    let pending = 0
    const handle = Effect.fn('handle')(function* (
      incoming: IncomingMessage,
      outgoing: ServerResponse,
    ): Effect.fn.Return<void, DiskRefused> {
      if (tooLarge(incoming)) {
        only(outgoing, 413)
        return
      }
      const request = requestFrom(incoming, outgoing, limits.bytes.upload)
      if (request === undefined) only(outgoing, 400)
      else yield* sendBack(yield* answerOf(() => answer(request, incoming.socket.remoteAddress ?? '')), outgoing)
    })
    const server = createServer(
      {
        requestTimeout: limits.seconds.forOneRequest * 1_000,
        headersTimeout: limits.seconds.forTheHeaders * 1_000,
        keepAliveTimeout: limits.seconds.betweenRequests * 1_000,
        connectionsCheckingInterval: 1_000,
        maxHeaderSize: 32 * 1_024,
      },
      (incoming, outgoing) => {
        pending += 1
        outgoing.once('close', () => {
          pending -= 1
        })
        const failed = (error: unknown): void => {
          if (outgoing.destroyed || outgoing.writableEnded) return
          report(error)
          if (outgoing.headersSent) outgoing.destroy()
          else only(outgoing, 500)
        }
        aside(failed, asItCame(handle(incoming, outgoing)))
      },
    )
    const sockets = new WebSocketServer({ noServer: true, maxPayload: limits.bytes.message })
    server.on('upgrade', (request, socket, head) => {
      const { origin } = request.headers,
        said = addressHeader === undefined ? '' : lastOf(request.headers[addressHeader.toLowerCase()]),
        from = said === '' ? (request.socket.remoteAddress ?? '') : said
      if (
        request.url?.split('?')[0] !== '/live' ||
        (origin !== undefined && !isKnown(origin)) ||
        open.size >= limits.atOnce.lines ||
        rooms.silentFrom(from) >= limits.atOnce.silentLinesFromOneAddress
      ) {
        refuse(socket)
        return
      }
      sockets.handleUpgrade(request, socket, head, (line) => {
        const connection = rooms.connect(
          {
            send: (text) => {
              if (line.readyState === line.OPEN) line.send(text)
            },
            close: () => {
              line.close()
            },
          },
          from,
        )
        const heard = (): void => {
          open.set(line, { connection, unanswered: 0, at: rooms.now })
        }
        heard()
        line.on('pong', heard)
        line.on('message', (data: Buffer, isBinary) => {
          if (isBinary) connection.end()
          else connection.said(data.toString('utf8'))
        })
        line.on('error', () => {
          line.terminate()
        })
        line.on('close', () => {
          open.delete(line)
          connection.end()
        })
      })
    })
    yield* Effect.callback<void>((resume) => {
      const failed = (error: Error): void => {
        resume(Effect.die(error))
      }
      server.once('error', failed)
      server.listen(port, host, () => {
        server.off('error', failed)
        resume(Effect.void)
      })
    })
    const stop = every(report, nowEvery, () => {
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
    const at = server.address()
    return {
      port: typeof at === 'object' && at !== null ? at.port : port,
      get pendingRequests() {
        return pending
      },
      get pendingWebSockets() {
        return open.size
      },
      close: Effect.callback<void>((resume) => {
        stop()
        for (const line of open.keys()) line.terminate()
        sockets.close()
        server.close(() => {
          resume(Effect.void)
        })
        server.closeAllConnections()
      }),
    }
  })
