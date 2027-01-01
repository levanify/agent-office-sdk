import { Context, Effect, Layer, Redacted } from 'effect'
import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { parseEnv, promisify } from 'node:util'
import { layerHostApp, People } from '@agent-access/client/effect'
import { CannotStart, localFolder, startLocalDatabase, startServer } from '@office/server/effect'
import { openAI } from './openai-chat.ts'
import { startExampleChat } from './example-chat.ts'
import { environment, artifactProviders, filledIn } from './settings.ts'
import { outside, type OutsideFailed } from './outside.ts'
import { builtApp, command, ifThere, notStarted, tell, untilStopped } from './run.ts'

const office = 'http://localhost:4101',
  port = 4300
const databaseForChat = Effect.fn('databaseForChat')(function* () {
  const { owner, password } = yield* startLocalDatabase(),
    address = new URL(owner)
  const docker = (args: readonly string[]): Effect.Effect<string, OutsideFailed> =>
    Effect.map(
      outside(() => promisify(execFile)('docker', ['exec', 'agent-office-db', ...args])),
      ({ stdout }) => stdout.trim(),
    )
  const there = yield* docker([
    'psql',
    '-U',
    'office_owner',
    '-d',
    'postgres',
    '-Atc',
    "select datname from pg_database where datname='office_chat'",
  ])
  if (there === '') yield* docker(['createdb', '-U', 'office_owner', 'office_chat'])
  address.pathname = '/office_chat'
  return { owner: address.href, password }
})

const localSecret = Effect.fn('localSecret')(function* (folder: string) {
  const file = `${folder}/host-secret`,
    there = yield* ifThere(() => readFile(file, 'utf8'))
  if (there !== undefined) return there.trim()
  const secret = randomBytes(32).toString('hex')
  yield* outside(() => writeFile(file, `${secret}\n`, { flag: 'wx', mode: 0o600 }))
  return secret
})

const start = Effect.gen(function* () {
  const here = yield* environment,
    providers = yield* artifactProviders(here)
  const folder = `${localFolder()}chat`,
    openAIKey =
      filledIn(here, 'OPENAI_API_KEY') ?? parseEnv(yield* outside(() => readFile('.env', 'utf8')))['OPENAI_API_KEY']
  if (openAIKey === undefined || openAIKey.trim() === '')
    return yield* Effect.die(new Error('Set OPENAI_API_KEY in the project .env file'))
  yield* outside(() => mkdir(folder, { recursive: true, mode: 0o700 }))
  const appFolder = yield* builtApp,
    secret = yield* localSecret(folder)
  const started = yield* startServer({
    ...providers,
    database: yield* databaseForChat(),
    files: `${folder}/files`,
    port: 4101,
    host: '127.0.0.1',
    address: office,
    people: (project) =>
      Layer.build(
        layerHostApp({
          ...project,
          project: 'office',
          secret: Redacted.make(secret),
          signInUrl: `http://localhost:${port}/`,
        }),
      ).pipe(
        Effect.map(Context.get(People)),
        Effect.scoped,
        Effect.mapError(({ message }) => new CannotStart({ message })),
      ),
    alsoFrom: [`http://localhost:${port}`],
    ...(appFolder === undefined ? {} : { appFolder }),
  })
  const chat = yield* startExampleChat({
    office,
    port,
    key: { address: office, secret, organisation: { id: 'local', name: 'Office chat' } },
    responses: openAI(openAIKey),
    folder: fileURLToPath(new URL('../../dist-chat/', import.meta.url)),
    person: { id: 'local-user', name: 'You' },
    report: (error) => {
      tell(`Chat request failed (${error instanceof Error ? error.name : 'unknown error'})`)
    },
  })
  tell(`Open ${chat.address}`)
  untilStopped(Effect.all([chat.close, started.office.close], { concurrency: 'unbounded' }))
})
command(start, (error) => {
  notStarted(error)
  process.exit(1)
})
