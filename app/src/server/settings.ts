import { CannotStart, limits, type BucketAt, type StartOptions } from '@office/server/effect'
import { readFile } from 'node:fs/promises'
import { Effect, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { outside, type OutsideFailed } from './outside.ts'
import { tell } from './run.ts'
import { trialIn } from './trial.ts'

export type Environment = Readonly<Record<string, string | undefined>>
export const environment: Effect.Effect<Environment> = Effect.sync(() => ({ ...process.env }))

export type ReadFile = (path: string) => Effect.Effect<string, OutsideFailed>
export const textOf: ReadFile = (path) => outside(() => readFile(path, 'utf8'))

export const filledIn = (environment: Environment, name: string): string | undefined => {
  const given = environment[name]
  return given === undefined || given.trim() === '' ? undefined : given
}

const names = [
  'OFFICE_ADDRESS',
  'OFFICE_DATABASE',
  'OFFICE_DATABASE_CONNECTIONS',
  'OFFICE_DATABASE_PASSWORD',
  'OFFICE_DATABASE_PASSWORD_FILE',
  'OFFICE_DATABASE_POOLER',
  'OFFICE_FILES',
  'OFFICE_HOST',
  'OFFICE_ISOLATED_WORKERS',
  'OFFICE_LICENCE_FILE',
  'OFFICE_OTHER_ADDRESSES',
  'OFFICE_PDF_PAGES',
  'OFFICE_PORT',
  'OFFICE_RECORD',
  'OFFICE_RUST_ENGINE',
  'OFFICE_SERVER_NAME',
  'OFFICE_TRIAL_FILE',
  'OFFICE_WORKER_MEMORY',
] as const
type Name = (typeof names)[number]
const isOrigin = (text: string): boolean =>
  URL.canParse(text) && /^https?:$/.test(new URL(text).protocol) && new URL(text).href === `${new URL(text).origin}/`
const address = 'It is like https://office.example.com, with nothing after the name'

export const artifactProviders = (
  environment: Environment,
): Effect.Effect<Pick<StartOptions, 'pdfPages'>, CannotStart> => {
  const mode = readAs(Schema.optional(Schema.Literals(['true', 'false'])), environment['OFFICE_PDF_PAGES'])
  if (Result.isFailure(mode)) return new CannotStart({ message: 'OFFICE_PDF_PAGES must be true or false' })
  return Effect.succeed(mode.success === 'true' ? { pdfPages: true } : {})
}

export function rustEngineIn(environment: Environment): Pick<StartOptions, 'rustEngine'> {
  const rustEngine = environment['OFFICE_RUST_ENGINE']?.trim() ?? ''
  return rustEngine === '' ? {} : { rustEngine: rustEngine === 'off' ? false : rustEngine }
}

export const workerMemoryIn = (
  environment: Environment,
): Effect.Effect<Pick<StartOptions, 'workerMemory'>, CannotStart> => {
  const given = environment['OFFICE_WORKER_MEMORY']?.trim() ?? '',
    workerMemory = Number(given === '' ? 2_048 : given)
  if (!Number.isInteger(workerMemory) || workerMemory < 2_048 || workerMemory > 65_536)
    return new CannotStart({
      message: `OFFICE_WORKER_MEMORY is "${given}". It is a number of MB from 2048 to 65536, such as 4096`,
    })
  return Effect.succeed(workerMemory === 2_048 ? {} : { workerMemory })
}

const bucketNames = ['S3_ENDPOINT', 'AWS_ACCESS_KEY_ID', 'AWS_SECRET_ACCESS_KEY'] as const
export const bucketIn = Effect.fn('bucketIn')(function* (
  environment: Environment,
): Effect.fn.Return<BucketAt | undefined, CannotStart> {
  const given = (name: string): string => environment[name]?.trim() ?? '',
    region = given('S3_REGION'),
    bucket = given('S3_BUCKET'),
    endpoint = given('S3_ENDPOINT')
  if (bucket === '') return undefined
  const missing = bucketNames.find((name) => given(name) === '')
  if (missing !== undefined)
    return yield* new CannotStart({ message: `Set ${missing}. S3_BUCKET needs ${bucketNames.join(', ')}` })
  if (!/^https?:\/\/[^\s?#@]+$/.test(endpoint) || !URL.canParse(endpoint))
    return yield* new CannotStart({
      message: `S3_ENDPOINT is "${endpoint}". It is like https://ACCOUNT.r2.cloudflarestorage.com, without the name of the bucket`,
    })
  return {
    bucket,
    endpoint,
    region: region === '' ? 'auto' : region,
    accessKeyId: given('AWS_ACCESS_KEY_ID'),
    secretAccessKey: given('AWS_SECRET_ACCESS_KEY'),
  }
})

export interface ServerSettings extends Omit<StartOptions, 'people' | 'report' | 'tell' | 'appFolder'> {
  readonly host: string
}
export const readSettings = Effect.fn('readSettings')(function* (
  environment: Environment,
  readFile: ReadFile,
  publicKey: string | undefined,
): Effect.fn.Return<ServerSettings, CannotStart> {
  const unknown = Object.keys(environment).find(
    (key) => key.startsWith('OFFICE_') && !names.some((name) => name === key),
  )
  if (unknown !== undefined)
    return yield* new CannotStart({ message: `There is no setting ${unknown}. The settings are ${names.join(', ')}` })
  if (Result.isFailure(readAs(Schema.optional(Schema.Literal('required')), environment['OFFICE_ISOLATED_WORKERS'])))
    return yield* new CannotStart({ message: 'OFFICE_ISOLATED_WORKERS must be required when configured' })
  const providers = yield* artifactProviders(environment)
  const given = (name: Name): string | undefined => {
    const text = environment[name]?.trim()
    return text === '' ? undefined : text
  }
  const needed = (name: Name, how: string): Effect.Effect<string, CannotStart> => {
    const text = given(name)
    return text === undefined ? new CannotStart({ message: `Set ${name}. ${how}` }) : Effect.succeed(text)
  }
  const fileAt = (name: Name): Effect.Effect<string | undefined, CannotStart> => {
    const path = given(name)
    return path === undefined
      ? Effect.undefined
      : Effect.mapError(
          readFile(path),
          ({ cause }) =>
            new CannotStart({
              message: `${name} says ${path}, and this file cannot be read. Check the path, and that the user who runs the server may read it`,
              cause,
            }),
        )
  }
  const origin = yield* needed('OFFICE_ADDRESS', `It is the address that people type to open the app. ${address}`),
    others = (given('OFFICE_OTHER_ADDRESSES') ?? '')
      .split(',')
      .map((text) => text.trim())
      .filter((text) => text !== '')
  if (!isOrigin(origin)) return yield* new CannotStart({ message: `OFFICE_ADDRESS is "${origin}". ${address}` })
  for (const other of others)
    if (!isOrigin(other))
      return yield* new CannotStart({
        message: `OFFICE_OTHER_ADDRESSES has "${other}" in it. Write the addresses of your own pages with commas between them. ${address}`,
      })
  const port = Number(given('OFFICE_PORT') ?? 4100)
  if (!Number.isInteger(port) || port < 1 || port > 65_535)
    return yield* new CannotStart({
      message: `OFFICE_PORT is "${given('OFFICE_PORT') ?? ''}". It is a number from 1 to 65535, such as 4100`,
    })
  const fromFile = yield* fileAt('OFFICE_DATABASE_PASSWORD_FILE'),
    password = (
      fromFile ??
      (yield* needed(
        'OFFICE_DATABASE_PASSWORD',
        'It is the password of the database. Or put the password in a file, and set OFFICE_DATABASE_PASSWORD_FILE to its path',
      ))
    ).trim()
  if (password === '')
    return yield* new CannotStart({
      message: 'The file that OFFICE_DATABASE_PASSWORD_FILE names is empty. Put the password of the database in it',
    })
  const connections = given('OFFICE_DATABASE_CONNECTIONS')
  if (
    connections !== undefined &&
    !(/^\d{1,4}$/.test(connections) && Number(connections) >= limits.atOnce.fewestConnections)
  )
    return yield* new CannotStart({
      message: `OFFICE_DATABASE_CONNECTIONS is "${connections}". It is how many connections to the database the server opens at most, and at least ${limits.atOnce.fewestConnections}`,
    })
  const pooler = given('OFFICE_DATABASE_POOLER'),
    record = given('OFFICE_RECORD'),
    server = given('OFFICE_SERVER_NAME')
  const trial = yield* fileAt('OFFICE_TRIAL_FILE')
  if (trial !== undefined && publicKey !== undefined)
    return yield* new CannotStart({
      message: 'This copy of the software is for one customer, and has no trials. Leave out OFFICE_TRIAL_FILE',
    })
  return {
    ...providers,
    ...(yield* workerMemoryIn(environment)),
    ...rustEngineIn(environment),
    address: new URL(origin).origin,
    port,
    host: given('OFFICE_HOST') ?? '127.0.0.1',
    files:
      (yield* bucketIn(environment)) ??
      (yield* needed(
        'OFFICE_FILES',
        'It is the folder where the server keeps the files, such as /data/files. Or set S3_BUCKET to keep them in a bucket',
      )),
    database: {
      owner: yield* databaseAt('OFFICE_DATABASE', yield* needed('OFFICE_DATABASE', exampleDatabase), password),
      password,
      ...(pooler === undefined ? {} : { pooler: yield* databaseAt('OFFICE_DATABASE_POOLER', pooler, password) }),
      ...(connections === undefined ? {} : { mostConnections: Number(connections) }),
    },
    ...(record === undefined ? {} : { record }),
    alsoFrom: others.map((other) => new URL(other).origin),
    ...(server === undefined ? {} : { server }),
    ...(yield* licenceFrom(yield* fileAt('OFFICE_LICENCE_FILE'), publicKey)),
    ...(trial === undefined ? {} : { plans: yield* trialIn(trial, tell) }),
  }
})

const exampleDatabase =
  'It is the address of the database without its password, like postgres://office_owner@database:5432/office'
const databaseAt = Effect.fn('databaseAt')(function* (
  name: Name,
  text: string,
  password: string,
): Effect.fn.Return<string, CannotStart> {
  const at = URL.canParse(text) ? new URL(text) : undefined
  if (at === undefined || !/^postgres(ql)?:$/.test(at.protocol) || at.username === '' || at.pathname.length < 2)
    return yield* new CannotStart({ message: `${name} cannot be read. ${exampleDatabase}` })
  if (at.password !== '')
    return yield* new CannotStart({
      message: `${name} has a password in it. Take it out, and set OFFICE_DATABASE_PASSWORD or OFFICE_DATABASE_PASSWORD_FILE`,
    })
  at.password = password
  return at.href
})
const licenceFrom = Effect.fn('licenceFrom')(function* (
  file: string | undefined,
  publicKey: string | undefined,
): Effect.fn.Return<Pick<StartOptions, 'licence'>, CannotStart> {
  if (publicKey === undefined) {
    if (file !== undefined)
      return yield* new CannotStart({
        message: 'This copy of the software needs no licence. Leave out OFFICE_LICENCE_FILE',
      })
    return {}
  }
  if (file === undefined)
    return yield* new CannotStart({
      message: 'Set OFFICE_LICENCE_FILE. It is the path of the licence file that you received with the software',
    })
  return { licence: { file, publicKey } }
})
