import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { parseEnv, promisify } from 'node:util'
import { z } from 'zod'
import { localFolder, startLocalDatabase, startServer } from '@office/server'
import { openAI } from './openai-chat.ts'
import { startExampleChat } from './example-chat.ts'
import { OfficeKey } from './example-people.ts'
import { artifactProviders } from './settings.ts'
import { builtApp, report, tell, whyNotStarted } from './run.ts'

const office = 'http://localhost:4101',
  port = 4300
async function databaseForChat(): Promise<{ readonly owner: string; readonly password: string }> {
  const { owner, password } = await startLocalDatabase(),
    address = new URL(owner)
  const docker = (args: readonly string[]): Promise<string> =>
    promisify(execFile)('docker', ['exec', 'agent-office-db', ...args]).then(({ stdout }) => stdout.trim())
  const there = await docker([
    'psql',
    '-U',
    'office_owner',
    '-d',
    'postgres',
    '-Atc',
    "select datname from pg_database where datname='office_chat'",
  ])
  if (there === '') await docker(['createdb', '-U', 'office_owner', 'office_chat'])
  address.pathname = '/office_chat'
  return { owner: address.href, password }
}

async function localKey(folder: string, first: string | undefined): Promise<OfficeKey> {
  const file = `${folder}/office-key.json`
  if (first === undefined) return OfficeKey.parse(JSON.parse(await readFile(file, 'utf8')))
  const send = async (path: string, body: object, cookie = ''): Promise<Response> => {
    const answer = await fetch(office + path, {
      method: 'POST',
      headers: { origin: office, 'content-type': 'application/json', cookie },
      body: JSON.stringify(body),
    })
    if (!answer.ok) throw new Error(`Local chat setup failed at ${path} (HTTP ${answer.status})`)
    return answer
  }
  const account = { email: 'owner@chat.example', password: randomBytes(32).toString('hex') }
  await writeFile(`${folder}/owner.json`, JSON.stringify(account), { flag: 'wx', mode: 0o600 })
  const made = await send('/sign-in/new', { ...account, key: new URL(first).hash.slice(5), name: 'Local owner' })
  const founded = await send('/sign-in/found', {
    ...z.object({ arrival: z.string() }).parse(await made.json()),
    name: 'Office chat',
  })
  const cookie = founded.headers
    .getSetCookie()
    .map((line) => line.split(';')[0])
    .join('; ')
  const key = OfficeKey.parse(await (await send('/v1/signing-keys', { name: 'Local chat' }, cookie)).json())
  await writeFile(file, JSON.stringify(key), { flag: 'wx', mode: 0o600 })
  await send('/sign-out', {}, cookie)
  return key
}

async function start(): Promise<void> {
  const providers = artifactProviders(process.env)
  const folder = `${localFolder()}chat`,
    openAIKey = process.env['OPENAI_API_KEY'] ?? parseEnv(await readFile('.env', 'utf8'))['OPENAI_API_KEY']
  if (openAIKey === undefined || openAIKey.trim() === '') throw new Error('Set OPENAI_API_KEY in the project .env file')
  await mkdir(folder, { recursive: true, mode: 0o700 })
  const appFolder = await builtApp()
  const started = await startServer({
    ...providers,
    database: await databaseForChat(),
    files: `${folder}/files`,
    port: 4101,
    host: '127.0.0.1',
    address: office,
    alsoFrom: [`http://localhost:${port}`],
    ...(appFolder === undefined ? {} : { appFolder }),
  })
  const key = await localKey(folder, started.firstLink)
  const chat = await startExampleChat({
    office,
    port,
    key,
    responses: openAI(openAIKey),
    folder: fileURLToPath(new URL('../../dist-chat/', import.meta.url)),
    person: { id: 'local-user', name: 'You', email: 'user@chat.example' },
    report: (error) => {
      tell(`Chat request failed (${error instanceof Error ? error.name : 'unknown error'})`)
    },
  })
  tell(`Open ${chat.address}`)
  const stop = (): void => {
    Promise.all([chat.close(), started.office.close()]).then(
      () => process.exit(0),
      (error: unknown) => {
        report(error)
        process.exit(1)
      },
    )
  }
  process.once('SIGINT', stop)
  process.once('SIGTERM', stop)
}
await start().catch((error: unknown) => {
  report(whyNotStarted(error))
  process.exit(1)
})
