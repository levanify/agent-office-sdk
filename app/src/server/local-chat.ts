import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { parseEnv, promisify } from 'node:util'
import { hostApp } from '@agent-access/client'
import { localFolder, startLocalDatabase, startServer } from '@office/server'
import { openAI } from './openai-chat.ts'
import { startExampleChat } from './example-chat.ts'
import { artifactProviders } from './settings.ts'
import { builtApp, isMissing, report, tell, whyNotStarted } from './run.ts'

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

async function localSecret(folder: string): Promise<string> {
  const file = `${folder}/host-secret`,
    there = await readFile(file, 'utf8').catch((error: unknown) => {
      if (isMissing(error)) return undefined
      throw error
    })
  if (there !== undefined) return there.trim()
  const secret = randomBytes(32).toString('hex')
  await writeFile(file, `${secret}\n`, { flag: 'wx', mode: 0o600 })
  return secret
}

async function start(): Promise<void> {
  const providers = artifactProviders(process.env)
  const folder = `${localFolder()}chat`,
    openAIKey = process.env['OPENAI_API_KEY'] ?? parseEnv(await readFile('.env', 'utf8'))['OPENAI_API_KEY']
  if (openAIKey === undefined || openAIKey.trim() === '') throw new Error('Set OPENAI_API_KEY in the project .env file')
  await mkdir(folder, { recursive: true, mode: 0o700 })
  const appFolder = await builtApp(),
    secret = await localSecret(folder)
  const started = await startServer({
    ...providers,
    database: await databaseForChat(),
    files: `${folder}/files`,
    port: 4101,
    host: '127.0.0.1',
    address: office,
    people: (project) => hostApp({ ...project, project: 'office', secret, signInUrl: `http://localhost:${port}/` }),
    alsoFrom: [`http://localhost:${port}`],
    ...(appFolder === undefined ? {} : { appFolder }),
  })
  const chat = await startExampleChat({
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
