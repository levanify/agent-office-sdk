import { Cause, Effect, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { readFile } from 'node:fs/promises'
import { createServer, type IncomingMessage, type ServerResponse } from 'node:http'
import { basename, extname, join } from 'node:path'
import { text } from 'node:stream/consumers'
import { Asked, ExampleAgent } from './example-agent.ts'
import { ExamplePeople, type OfficeSecret, type Person } from './example-people.ts'
import { ChatFailure, generate, model, type Responses } from './openai-chat.ts'
import { itself, outside } from './outside.ts'
import { begin, isMissing } from './run.ts'

export interface ExampleChat {
  readonly responses?: Responses
  readonly office: string
  readonly key: OfficeSecret
  readonly port: number
  readonly folder: string
  readonly person: Person
  readonly pause?: () => Effect.Effect<void>
  readonly report: (error: unknown) => void
}
const kinds: Readonly<Record<string, string>> = {
  '.js': 'text/javascript',
  '.css': 'text/css',
  '.wasm': 'application/wasm',
}
const goneWith = (response: ServerResponse): AbortSignal => {
  const gone = new AbortController()
  response.once('close', () => {
    gone.abort()
  })
  return gone.signal
}
const readJson = Schema.decodeUnknownEffect(Schema.fromJsonString(Schema.Unknown))
const rulesFor = (office: string): string =>
  `default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self' ${office} ${office.replace(/^http/, 'ws')}; worker-src 'self' blob:; frame-src blob:; object-src 'none'; base-uri 'none'; frame-ancestors 'none'`

export const startExampleChat = Effect.fn('startExampleChat')(function* ({
  responses,
  office,
  key,
  port,
  folder,
  person,
  pause = () => Effect.void,
  report,
}: ExampleChat) {
  const people = new ExamplePeople(office, key, responses === undefined ? undefined : model)
  const page = (response: ServerResponse) =>
    Effect.gen(function* () {
      const live = responses === undefined ? '' : `<meta name="office-model" content="${model}">`
      const html = (yield* outside(() => readFile(join(folder, 'chat.html'), 'utf8'))).replace(
        '<head>',
        `<head>${live}<meta name="office-server" content="${office}">`,
      )
      response
        .writeHead(200, {
          'content-type': 'text/html',
          'content-security-policy': rulesFor(office),
          'cache-control': 'no-cache',
        })
        .end(html)
    })
  const chat = (request: IncomingMessage, response: ServerResponse) =>
    Effect.gen(function* () {
      const asked = readAs(
        Asked,
        yield* readJson(yield* outside(() => text(request))).pipe(
          Effect.catchTag('SchemaError', (error) => Effect.die(error)),
        ),
      )
      if (Result.isFailure(asked) || asked.success.text.trim() === '') {
        response.writeHead(400).end()
        return
      }
      const gone = goneWith(response)
      response.writeHead(200, { 'content-type': 'application/x-ndjson', 'cache-control': 'no-store' })
      const say = (line: object): void => {
        response.write(`${JSON.stringify(line)}\n`)
      }
      const failed = (cause: Cause.Cause<unknown>, otherwise: string): Effect.Effect<null> =>
        Effect.sync(() => {
          const error = itself(Cause.squash(cause))
          report(error)
          if (!response.destroyed)
            say({ kind: 'error', text: error instanceof ChatFailure ? error.message : otherwise })
          return null
        })
      const local =
        asked.success.mode === undefined &&
        /^raise what i selected by -?\d+(?:\.\d+)?%$/i.test(asked.success.text.trim())
      const plan =
        responses === undefined || local || asked.success.mode !== undefined
          ? undefined
          : yield* generate(responses, asked.success, gone).pipe(
              Effect.catchCause((cause) =>
                failed(cause, 'The model did not return a usable response. Try again with a shorter request.'),
              ),
            )
      if (plan === null || gone.aborted) {
        response.end()
        return
      }
      if (plan?.files.length === 0) {
        say({ kind: 'text', text: plan.reply })
        response.end()
        return
      }
      const agent = new ExampleAgent(yield* people.agentOf(person), say, pause)
      const work =
        responses !== undefined && !local && asked.success.mode !== undefined
          ? agent.selected(responses, asked.success, gone)
          : plan === undefined
            ? agent.answer(asked.success)
            : agent.write(plan)
      yield* Effect.catchCause(work, (cause) =>
        responses === undefined
          ? Effect.failCause(cause)
          : failed(cause, 'Office could not finish the edit. Check your files before retrying.'),
      )
      response.end()
    })
  const answer = (request: IncomingMessage, response: ServerResponse) =>
    Effect.gen(function* () {
      const { pathname } = new URL(request.url ?? '/', 'http://localhost'),
        own =
          request.method === 'POST' &&
          (request.headers.origin === undefined || new URL(request.headers.origin).host === request.headers.host)
      if (
        request.headers.host !== `localhost:${request.socket.localPort}` ||
        (responses !== undefined &&
          request.method === 'POST' &&
          request.headers.origin !== `http://${request.headers.host}`)
      ) {
        response.writeHead(403).end()
        return
      }
      if (own && pathname === '/office-token')
        response
          .writeHead(200, { 'content-type': 'text/plain', 'cache-control': 'no-store' })
          .end(yield* people.tokenFor(person))
      else if (own && pathname === '/chat') yield* chat(request, response)
      else if (request.method === 'GET' && pathname === '/') yield* page(response)
      else if (request.method === 'GET' && pathname.startsWith('/assets/'))
        response
          .writeHead(200, { 'content-type': kinds[extname(pathname)] ?? 'application/octet-stream' })
          .end(yield* outside(() => readFile(join(folder, 'assets', basename(pathname)))))
      else response.writeHead(404).end()
    })
  const server = createServer((request, response) => {
    begin(
      Effect.catchCause(answer(request, response), (cause) =>
        Effect.sync(() => {
          const error = itself(Cause.squash(cause))
          if (response.headersSent) {
            report(error)
            response.destroy()
            return
          }
          if (isMissing(error)) {
            response.writeHead(404).end()
            return
          }
          report(error)
          response.writeHead(500).end()
        }),
      ),
    )
  })
  yield* Effect.callback<void>((resume) => {
    server.once('error', (error) => {
      resume(Effect.die(error))
    })
    server.listen(port, '127.0.0.1', () => {
      resume(Effect.void)
    })
  })
  const at = server.address()
  return {
    address: `http://localhost:${typeof at === 'object' && at !== null ? at.port : port}`,
    close: Effect.callback<void>((resume) => {
      server.close(() => {
        resume(Effect.void)
      })
      server.closeAllConnections()
    }),
  }
})
