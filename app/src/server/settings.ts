import { CannotStart, type StartOptions } from '@office/server'
import { z } from 'zod'
import { tell } from './run.ts'
import { trialIn } from './trial.ts'

export type Environment = Readonly<Record<string, string | undefined>>
export type ReadFile = (path: string) => Promise<string>

const names = [
  'OFFICE_ADDRESS',
  'OFFICE_DATABASE',
  'OFFICE_DATABASE_PASSWORD',
  'OFFICE_DATABASE_PASSWORD_FILE',
  'OFFICE_FILES',
  'OFFICE_HOST',
  'OFFICE_ISOLATED_WORKERS',
  'OFFICE_LICENCE_FILE',
  'OFFICE_OTHER_ADDRESSES',
  'OFFICE_PDF_PAGES',
  'OFFICE_PORT',
  'OFFICE_RECORD',
  'OFFICE_SERVER_NAME',
  'OFFICE_SIGN_IN_FILE',
  'OFFICE_TRIAL_FILE',
  'OFFICE_WORKER_MEMORY',
] as const
type Name = (typeof names)[number]
const isOrigin = (text: string): boolean =>
  URL.canParse(text) && /^https?:$/.test(new URL(text).protocol) && new URL(text).href === `${new URL(text).origin}/`
const address = 'It is like https://office.example.com, with nothing after the name'
const ProviderFile = z.array(
  z.strictObject({
    name: z.string().regex(/^[a-z0-9-]{1,40}$/, 'small letters, digits and hyphens'),
    title: z.string().min(1),
    issuer: z.url(),
    client: z.string().min(1),
    secret: z.string().min(1).optional(),
    trustsEmail: z.boolean().optional(),
  }),
)

export function artifactProviders(environment: Environment): Pick<StartOptions, 'pdfPages'> {
  const enabled = (name: Name): boolean => {
    const mode = z.enum(['true', 'false']).optional().safeParse(environment[name])
    if (!mode.success) throw new CannotStart(`${name} must be true or false`)
    return mode.data === 'true'
  }
  return enabled('OFFICE_PDF_PAGES') ? { pdfPages: true } : {}
}

export function workerMemoryIn(environment: Environment): Pick<StartOptions, 'workerMemory'> {
  const given = environment['OFFICE_WORKER_MEMORY']?.trim() ?? '',
    workerMemory = Number(given === '' ? 2_048 : given)
  if (!Number.isInteger(workerMemory) || workerMemory < 2_048 || workerMemory > 65_536)
    throw new CannotStart(`OFFICE_WORKER_MEMORY is "${given}". It is a number of MB from 2048 to 65536, such as 4096`)
  return workerMemory === 2_048 ? {} : { workerMemory }
}

export async function readSettings(
  environment: Environment,
  readFile: ReadFile,
  publicKey: string | undefined,
): Promise<StartOptions> {
  const unknown = Object.keys(environment).find(
    (key) => key.startsWith('OFFICE_') && !names.some((name) => name === key),
  )
  if (unknown !== undefined)
    throw new CannotStart(`There is no setting ${unknown}. The settings are ${names.join(', ')}`)
  if (!z.literal('required').optional().safeParse(environment['OFFICE_ISOLATED_WORKERS']).success)
    throw new CannotStart('OFFICE_ISOLATED_WORKERS must be required when configured')
  const providers = artifactProviders(environment)
  const given = (name: Name): string | undefined => {
    const text = environment[name]?.trim()
    return text === '' ? undefined : text
  }
  const needed = (name: Name, how: string): string => {
    const text = given(name)
    if (text === undefined) throw new CannotStart(`Set ${name}. ${how}`)
    return text
  }
  const fileAt = async (name: Name): Promise<string | undefined> => {
    const path = given(name)
    return path === undefined
      ? undefined
      : readFile(path).catch((error: unknown) => {
          throw new CannotStart(
            `${name} says ${path}, and this file cannot be read. Check the path, and that the user who runs the server may read it`,
            { cause: error },
          )
        })
  }
  const origin = needed('OFFICE_ADDRESS', `It is the address that people type to open the app. ${address}`),
    others = (given('OFFICE_OTHER_ADDRESSES') ?? '')
      .split(',')
      .map((text) => text.trim())
      .filter((text) => text !== '')
  if (!isOrigin(origin)) throw new CannotStart(`OFFICE_ADDRESS is "${origin}". ${address}`)
  for (const other of others)
    if (!isOrigin(other))
      throw new CannotStart(
        `OFFICE_OTHER_ADDRESSES has "${other}" in it. Write the addresses of your own pages with commas between them. ${address}`,
      )
  const port = Number(given('OFFICE_PORT') ?? 4100)
  if (!Number.isInteger(port) || port < 1 || port > 65_535)
    throw new CannotStart(
      `OFFICE_PORT is "${given('OFFICE_PORT') ?? ''}". It is a number from 1 to 65535, such as 4100`,
    )
  const fromFile = await fileAt('OFFICE_DATABASE_PASSWORD_FILE'),
    password = (
      fromFile ??
      needed(
        'OFFICE_DATABASE_PASSWORD',
        'It is the password of the database. Or put the password in a file, and set OFFICE_DATABASE_PASSWORD_FILE to its path',
      )
    ).trim()
  if (password === '')
    throw new CannotStart(
      'The file that OFFICE_DATABASE_PASSWORD_FILE names is empty. Put the password of the database in it',
    )
  const trial = await fileAt('OFFICE_TRIAL_FILE')
  if (trial !== undefined && publicKey !== undefined)
    throw new CannotStart(
      'This copy of the software is for one customer, and has no trials. Leave out OFFICE_TRIAL_FILE',
    )
  return {
    ...providers,
    ...workerMemoryIn(environment),
    address: new URL(origin).origin,
    port,
    host: given('OFFICE_HOST') ?? '127.0.0.1',
    files: needed('OFFICE_FILES', 'It is the folder where the server keeps the files, such as /data/files'),
    database: { owner: databaseAt(needed('OFFICE_DATABASE', exampleDatabase), password), password },
    ...(given('OFFICE_RECORD') === undefined ? {} : { record: needed('OFFICE_RECORD', '') }),
    alsoFrom: others.map((other) => new URL(other).origin),
    signInWith: providersIn(await fileAt('OFFICE_SIGN_IN_FILE')),
    ...(given('OFFICE_SERVER_NAME') === undefined ? {} : { server: needed('OFFICE_SERVER_NAME', '') }),
    ...licenceFrom(await fileAt('OFFICE_LICENCE_FILE'), publicKey),
    ...(trial === undefined ? {} : { plans: trialIn(trial, tell) }),
  }
}

const exampleDatabase =
  'It is the address of the database without its password, like postgres://office_owner@database:5432/office'
function databaseAt(text: string, password: string): string {
  const at = URL.canParse(text) ? new URL(text) : undefined
  if (at === undefined || !/^postgres(ql)?:$/.test(at.protocol) || at.username === '' || at.pathname.length < 2)
    throw new CannotStart(`OFFICE_DATABASE cannot be read. ${exampleDatabase}`)
  if (at.password !== '')
    throw new CannotStart(
      'OFFICE_DATABASE has a password in it. Take it out, and set OFFICE_DATABASE_PASSWORD or OFFICE_DATABASE_PASSWORD_FILE',
    )
  at.password = password
  return at.href
}
function providersIn(file: string | undefined): NonNullable<StartOptions['signInWith']> {
  if (file === undefined) return []
  const read = ProviderFile.safeParse(parsed(file))
  if (!read.success)
    throw new CannotStart(
      `The file that OFFICE_SIGN_IN_FILE names is not right. ${read.error.issues
        .slice(0, 3)
        .map((issue) => `${issue.path.length === 0 ? 'All of it' : issue.path.join('.')}: ${issue.message}`)
        .join(
          '. ',
        )}. It is like [{ "name": "entra", "title": "Sign in with Microsoft", "issuer": "https://...", "client": "...", "secret": "..." }]`,
    )
  return read.data.map(({ secret, trustsEmail, ...provider }) => ({
    ...provider,
    ...(secret === undefined ? {} : { secret }),
    ...(trustsEmail === undefined ? {} : { trustsEmail }),
  }))
}
function parsed(text: string): unknown {
  try {
    return z.unknown().parse(JSON.parse(text))
  } catch (error) {
    throw new CannotStart('The file that OFFICE_SIGN_IN_FILE names is not JSON', { cause: error })
  }
}
function licenceFrom(file: string | undefined, publicKey: string | undefined): Pick<StartOptions, 'licence'> {
  if (publicKey === undefined) {
    if (file !== undefined)
      throw new CannotStart('This copy of the software needs no licence. Leave out OFFICE_LICENCE_FILE')
    return {}
  }
  if (file === undefined)
    throw new CannotStart(
      'Set OFFICE_LICENCE_FILE. It is the path of the licence file that you received with the software',
    )
  return { licence: { file, publicKey } }
}
