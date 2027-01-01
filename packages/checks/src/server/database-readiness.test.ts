import { parse } from 'yaml'
import { execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { promisify } from 'node:util'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { Schema } from 'effect'

const container = `office-readiness-${randomUUID().slice(0, 8)}`
const docker = async (...args: readonly string[]): Promise<string> =>
  (await promisify(execFile)('docker', [...args])).stdout.trim()
const inside = async (command: string): Promise<boolean> =>
  (await docker('exec', container, 'sh', '-c', `if ${command}; then echo yes; else echo no; fi`)) === 'yes'
const probe = Schema.Struct({
  services: Schema.Struct({
    database: Schema.Struct({
      healthcheck: Schema.Struct({ test: Schema.Tuple([Schema.Literal('CMD-SHELL'), Schema.String]) }),
    }),
  }),
})

beforeAll(async () => {
  const memory = ['--memory=640m', '--memory-swap=640m', '--tmpfs', '/var/lib/postgresql/data:rw,size=224m']
  const account = ['POSTGRES_USER=office_owner', 'POSTGRES_DB=office', 'POSTGRES_HOST_AUTH_METHOD=trust']
  const settings = [...memory, ...account.flatMap((one) => ['--env', one])]
  const onlySocket = ['postgres', '-c', 'listen_addresses=']
  await docker(
    'run',
    '--rm',
    '--detach',
    '--pull',
    'never',
    '--name',
    container,
    ...settings,
    'postgres:16',
    ...onlySocket,
  )
}, 60_000)
afterAll(() => docker('rm', '--force', container))

it('V01 calls a new database ready only when it answers over the network, as its first server does not [cap:WORK-H4]', async () => {
  const compose = await readFile(new URL('../../../../compose.yaml', import.meta.url), 'utf8'),
    [, ready] = Schema.decodeUnknownSync(probe)(parse(compose)).services.database.healthcheck.test
  await expect.poll(() => inside('pg_isready -q && ! pg_isready -q -h 127.0.0.1'), { timeout: 30_000 }).toBe(true)
  expect(await inside(ready)).toBe(false)
}, 60_000)
