import type { IncomingMessage, ServerResponse } from 'node:http'
import { Effect } from 'effect'
import { diskRefused, onDisk, type DiskRefused } from '../store/db/trouble.ts'
import { streamOf } from './web-streams.ts'

const host = /^(\[[\da-f:.]+\]|[\w.-]+)(:\d*)?$/i
const addressOf = ({ url = '', headers }: IncomingMessage): string | undefined => {
  const at = headers.host ?? 'localhost'
  return url.startsWith('/') && host.test(at) && URL.canParse('http://' + at + url) ? 'http://' + at + url : undefined
}
const headersOf = ({ rawHeaders }: IncomingMessage): Headers => {
  const headers = new Headers()
  for (let i = 0; i + 1 < rawHeaders.length; i += 2) headers.append(rawHeaders[i] ?? '', rawHeaders[i + 1] ?? '')
  return headers
}
const hasBody = ({ headers }: IncomingMessage): boolean =>
  headers['transfer-encoding'] !== undefined || Number(headers['content-length'] ?? 0) > 0

export const only = (outgoing: ServerResponse, status: number): void => {
  outgoing.writeHead(status, { connection: 'close', 'content-length': 0 }).end()
}
const untilGone = (outgoing: ServerResponse): AbortSignal => {
  const gone = new AbortController()
  outgoing.once('close', () => {
    if (!outgoing.writableFinished) gone.abort()
  })
  return gone.signal
}
export function requestFrom(incoming: IncomingMessage, outgoing: ServerResponse, most: number): Request | undefined {
  const address = addressOf(incoming),
    method = incoming.method ?? 'GET'
  if (address === undefined || /^(CONNECT|TRACE|TRACK)$/i.test(method)) return undefined
  const given = { method, headers: headersOf(incoming), signal: untilGone(outgoing) }
  if (method === 'GET' || method === 'HEAD' || !hasBody(incoming)) return new Request(address, given)
  const body = streamOf(incoming, {
    most,
    tooMuch: () => {
      if (!outgoing.headersSent) only(outgoing, 413)
    },
    left: () => {
      incoming.resume()
    },
    whenAnswered: (drop) => {
      outgoing.once('finish', drop)
    },
  })
  const whole = { ...given, body, duplex: 'half' }
  return new Request(address, whole)
}

type Reader = ReadableStreamDefaultReader<Uint8Array>
const written = (outgoing: ServerResponse, part: Uint8Array): Effect.Effect<void, DiskRefused> =>
  Effect.callback((resume) => {
    outgoing.write(part, (error) => {
      resume(error ? Effect.fail(diskRefused(error)) : Effect.void)
    })
  })
const isThere = (next: ReturnType<Reader['read']>): Effect.Effect<boolean, DiskRefused> =>
  Effect.raceFirst(
    Effect.as(
      onDisk(() => next),
      true,
    ),
    Effect.as(Effect.sleep(1), false),
  )
const leaving = (cancel: () => Promise<void>): Effect.Effect<void> =>
  Effect.catchTag(onDisk(cancel), 'DiskRefused', () => Effect.void)
const gone = (outgoing: ServerResponse): Effect.Effect<void> =>
  Effect.callback((resume) => {
    const left = (): void => {
      resume(Effect.void)
    }
    if (outgoing.destroyed) left()
    else outgoing.once('close', left)
    return Effect.sync(() => outgoing.off('close', left))
  })
const sendParts = Effect.fn('sendParts')(function* (
  reader: Reader,
  outgoing: ServerResponse,
  mayBeShort: boolean,
): Effect.fn.Return<void, DiskRefused> {
  let next = reader.read()
  if (mayBeShort && (yield* isThere(next))) {
    const first = yield* onDisk(() => next)
    next = first.done ? next : reader.read()
    if (first.done || ((yield* isThere(next)) && (yield* onDisk(() => next)).done)) {
      outgoing.end(first.value)
      return
    }
    yield* written(outgoing, first.value)
  }
  outgoing.flushHeaders()
  for (;;) {
    const { done, value } = yield* onDisk(() => next)
    if (done) break
    yield* written(outgoing, value)
    next = reader.read()
  }
  outgoing.end()
})
export const sendBack = (
  { body, headers, status }: Response,
  outgoing: ServerResponse,
): Effect.Effect<void, DiskRefused> =>
  Effect.suspend(() => {
    const left = leaving(() => body?.cancel() ?? Promise.resolve())
    if (outgoing.headersSent) return left
    for (const [name, value] of headers) if (name !== 'set-cookie') outgoing.setHeader(name, value)
    const cookies = headers.getSetCookie()
    if (cookies.length > 0) outgoing.setHeader('set-cookie', cookies)
    outgoing.statusCode = status
    if (body === null || outgoing.req.method === 'HEAD') {
      outgoing.end()
      return left
    }
    const reader: Reader = body.getReader(),
      mayBeShort = !headers.has('content-length') && !headers.get('content-type')?.startsWith('text/event-stream')
    return Effect.raceFirst(sendParts(reader, outgoing, mayBeShort), gone(outgoing)).pipe(
      Effect.ensuring(leaving(() => reader.cancel())),
    )
  })
