import { CannotStart, limits, type BucketAt, type StartOptions } from '@office/server'
import { Effect, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { tell } from './run.ts'
import { trialIn } from './trial.ts'

export type Environment = Readonly<Record<string, string | undefined>>
export type ReadFile = (path: string) => Effect.Effect<string>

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

export function artifactProviders(environment: Environment): Pick<StartOptions, 'pdfPages'> {
  const enabled = (name: Name): boolean => {
    const mode = readAs(Schema.optional(Schema.Literals(['true', 'false'])), environment[name])
    if (Result.isFailure(mode)) throw new CannotStart({ message: `${name} must be true or false` })
    return mode.success === 'true'
  }
  return enabled('OFFICE_PDF_PAGES') ? { pdfPages: true } : {}
}

export function rustEngineIn(environment: Environment): Pick<StartOptions, 'rustEngine'> {
  const rustEngine = environment['OFFICE_RUST_ENGINE']?.trim() ?? ''
  return rustEngine === '' ? {} : { rustEngine: rustEngine === 'off' ? false : rustEngine }
}

export function workerMemoryIn(environment: Environment): Pick<StartOptions, 'workerMemory'> {
  const given = environment['OFFICE_WORKER_MEMORY']?.trim() ?? '',
    workerMemory = Number(given === '' ? 2_048 : given)
  if (!Number.isInteger(workerMemory) || workerMemory < 2_048 || workerMemory > 65_536)
    throw new CannotStart({ message: `OFFICE_WORKER_MEMORY is "${given}". It is a number of MB from 2048 to 65536, such as 4096` })
  return workerMemory === 2_048 ? {} : { workerMemory }
}

const bucketNames = ['S3_ENDPOINT', 'AWS_ACCESS_KEY_ID', 'AWS_SECRET_ACCESS_KEY'] as const
export function bucketIn(environment: Environment): BucketAt | undefined {
  const given = (name: string): string => environment[name]?.trim() ?? '',
    region = given('S3_REGION'),
    bucket = given('S3_BUCKET'),
    endpoint = given('S3_ENDPOINT')
  if (bucket === '') return undefined
  const missing = bucketNames.find((name) => given(name) === '')
  if (missing !== undefined) throw new CannotStart({ message: `Set ${missing}. S3_BUCKET needs ${bucketNames.join(', ')}` })
  if (!/^https?:\/\/[^\s?#@]+$/.test(endpoint) || !URL.canParse(endpoint))
    throw new CannotStart({ message: `S3_ENDPOINT is "${endpoint}". It is like https://ACCOUNT.r2.cloudflarestorage.com, without the name of the bucket` }
    )
  return {
    bucket,
    endpoint,
    region: region === '' ? 'auto' : region,
    accessKeyId: given('AWS_ACCESS_KEY_ID'),
    secretAccessKey: given('AWS_SECRET_ACCESS_KEY'),
  }
}

export const readSettings = Effect.fn('readSettings')(function* (
  environment: Environment,
  readFile: ReadFile,
  publicKey: string | undefined,
) {
  const unknown = Object.keys(environment).find(
    (key) => key.startsWith('OFFICE_') && !names.some((name) => name === key),
  )
  if (unknown !== undefined)
    return yield* new CannotStart({ message: `There is no setting ${unknown}. The settings are ${names.join(', ')}` })
  if (Result.isFailure(readAs(Schema.optional(Schema.Literal('required')), environment['OFFICE_ISOLATED_WORKERS'])))
    return yield* new CannotStart({ message: 'OFFICE_ISOLATED_WORKERS must be required when configured' })
  const providers = artifactProviders(environment)
  const given = (name: Name): string | undefined => {
    const text = environment[name]?.trim()
    return text === '' ? undefined : text
  }
  const needed = (name: Name, how: string): string => {
    const text = given(name)
    if (text === undefined) throw new CannotStart({ message: `Set ${name}. ${how}` })
    return text
  }
  const fileAt = (name: Name) =>
    Effect.gen(function* () {
      const path = given(name)
      return path === undefined
        ? undefined
        : (yield* readFile(path)).catch((error: unknown) => {
            throw new CannotStart({ message: `${name} says ${path}, and this file cannot be read. Check the path, and that the user who runs the server may read it`, cause: error }
            )
          })
    })
  const origin = needed('OFFICE_ADDRESS', `It is the address that people type to open the app. ${address}`),
    others = (given('OFFICE_OTHER_ADDRESSES') ?? '')
      .split(',')
      .map((text) => text.trim())
      .filter((text) => text !== '')
  if (!isOrigin(origin)) return yield* new CannotStart({ message: `OFFICE_ADDRESS is "${origin}". ${address}` })
  for (const other of others)
    if (!isOrigin(other))
      return yield* new CannotStart({ message: `OFFICE_OTHER_ADDRESSES has "${other}" in it. Write the addresses of your own pages with commas between them. ${address}` }
      )
  const port = Number(given('OFFICE_PORT') ?? 4100)
  if (!Number.isInteger(port) || port < 1 || port > 65_535)
    return yield* new CannotStart({ message: `OFFICE_PORT is "${given('OFFICE_PORT') ?? ''}". It is a number from 1 to 65535, such as 4100` }
    )
  const fromFile = yield* fileAt('OFFICE_DATABASE_PASSWORD_FILE'),
    password = (
      fromFile ??
      needed(
        'OFFICE_DATABASE_PASSWORD',
        'It is the password of the database. Or put the password in a file, and set OFFICE_DATABASE_PASSWORD_FILE to its path',
      )
    ).trim()
  if (password === '')
    return yield* new CannotStart({ message: 'The file that OFFICE_DATABASE_PASSWORD_FILE names is empty. Put the password of the database in it' }
    )
  const connections = given('OFFICE_DATABASE_CONNECTIONS')
  if (
    connections !== undefined &&
    !(/^\d{1,4}$/.test(connections) && Number(connections) >= limits.atOnce.fewestConnections)
  )
    return yield* new CannotStart({ message: `OFFICE_DATABASE_CONNECTIONS is "${connections}". It is how many connections to the database the server opens at most, and at least ${limits.atOnce.fewestConnections}` }
    )
  const pooler = given('OFFICE_DATABASE_POOLER')
  const trial = yield* fileAt('OFFICE_TRIAL_FILE')
  if (trial !== undefined && publicKey !== undefined)
    return yield* new CannotStart({ message: 'This copy of the software is for one customer, and has no trials. Leave out OFFICE_TRIAL_FILE' }
    )
  return {
    ...providers,
    ...workerMemoryIn(environment),
    ...rustEngineIn(environment),
    address: new URL(origin).origin,
    port,
    host: given('OFFICE_HOST') ?? '127.0.0.1',
    files:
      bucketIn(environment) ??
      needed(
        'OFFICE_FILES',
        'It is the folder where the server keeps the files, such as /data/files. Or set S3_BUCKET to keep them in a bucket',
      ),
    database: {
      owner: databaseAt('OFFICE_DATABASE', needed('OFFICE_DATABASE', exampleDatabase), password),
      password,
      ...(pooler === undefined ? {} : { pooler: databaseAt('OFFICE_DATABASE_POOLER', pooler, password) }),
      ...(connections === undefined ? {} : { mostConnections: Number(connections) }),
    },
    ...(given('OFFICE_RECORD') === undefined ? {} : { record: needed('OFFICE_RECORD', '') }),
    alsoFrom: others.map((other) => new URL(other).origin),
    ...(given('OFFICE_SERVER_NAME') === undefined ? {} : { server: needed('OFFICE_SERVER_NAME', '') }),
    ...licenceFrom(yield* fileAt('OFFICE_LICENCE_FILE'), publicKey),
    ...(trial === undefined ? {} : { plans: trialIn(trial, tell) }),
  }
})

const exampleDatabase =
  'It is the address of the database without its password, like postgres://office_owner@database:5432/office'
function databaseAt(name: Name, text: string, password: string): string {
  const at = URL.canParse(text) ? new URL(text) : undefined
  if (at === undefined || !/^postgres(ql)?:$/.test(at.protocol) || at.username === '' || at.pathname.length < 2)
    throw new CannotStart({ message: `${name} cannot be read. ${exampleDatabase}` })
  if (at.password !== '')
    throw new CannotStart({ message: `${name} has a password in it. Take it out, and set OFFICE_DATABASE_PASSWORD or OFFICE_DATABASE_PASSWORD_FILE` }
    )
  at.password = password
  return at.href
}
function licenceFrom(file: string | undefined, publicKey: string | undefined): Pick<StartOptions, 'licence'> {
  if (publicKey === undefined) {
    if (file !== undefined)
      throw new CannotStart({ message: 'This copy of the software needs no licence. Leave out OFFICE_LICENCE_FILE' })
    return {}
  }
  if (file === undefined)
    throw new CannotStart({ message: 'Set OFFICE_LICENCE_FILE. It is the path of the licence file that you received with the software' }
    )
  return { licence: { file, publicKey } }
}
